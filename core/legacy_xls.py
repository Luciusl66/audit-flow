"""Fill and verify a reviewed BIFF8 workbook without a format conversion."""

from dataclasses import dataclass
from hashlib import sha256
import json
from shutil import copyfile
from typing import NamedTuple

from openpyxl import Workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import coordinate_to_tuple, get_column_letter
from openpyxl.worksheet.cell_range import CellRange

from core.excel_writer import excel_literal, open_book, require_excel_writer, run_excel_writer, set_native_formula
from core.recalc import Cache, Calculation, scan
from core.schema import AuditError
from core.section_writer import move_formula_rows


TEMPLATE_HASHES = {
    "4200": "fe49794da42230c339880025ccd996cdd16652b5a86fccfef6c1edae980c59cd",
    "4220": "90dccb880490051e7472b238e28e9921dce39471117417f3595503d194ddc396",
    "4250": "2a2eb16c6b1e4eb21fd926863ea2c6a6c76fa09c473eeefb55f612876f3560e4",
}


@dataclass(frozen=True)
class RowInsertion:
    sheet: str
    first: int
    count: int

    def moved_row(self, row):
        return row + self.count if row >= self.first else row

    def address(self, address):
        return self.formula(self.sheet, "=" + address)[1:]

    def formula(self, sheet, expression):
        if sheet != self.sheet and f"{self.sheet}!" not in expression and f"'{self.sheet}'!" not in expression:
            return expression
        return move_formula_rows(sheet, expression, self.sheet, self.moved_row)

    def expanded_heights(self, layout):
        offset = self.first - CellRange(layout.used).min_row
        heights = layout.heights
        return heights[:offset] + (heights[offset - 1],) * self.count + heights[offset:]


class LegacyXlsWriter:
    def __init__(self, blueprint, scratch, timeout):
        self.blueprint = blueprint
        self.timeout = timeout
        self.source = scratch / "template.xls"
        self.stage = scratch / blueprint.output_name
        self.report_path = scratch / f"{blueprint.output_stem}勾稽与来源.xlsx"
        self.writes = {}
        self.insertion = None

    def __enter__(self):
        copyfile(self.blueprint.template, self.source)
        if sha256(self.source.read_bytes()).hexdigest() != TEMPLATE_HASHES.get(self.blueprint.workpaper_code):
            raise AuditError("XLS 源模板与已核对的原件不一致，已停止发布。")
        self.book = Workbook()
        self.book.remove(self.book.active)
        return self

    def __exit__(self, *_):
        self.book.close()

    def amounts(self, spec, row, values):
        self.inputs(spec, row, 2, values)

    def inputs(self, spec, row, column, values):
        model_row = row
        insert = self.insertion
        if insert is not None and spec.name == insert.sheet and row >= insert.first:
            model_row = max(insert.first - 1, row - insert.count)
        for column, value in enumerate(values, column):
            letter = get_column_letter(column)
            if value is None:
                continue
            key = spec.name, f"{letter}{row}"
            if not any(f"{letter}{model_row}" in area for area in spec.inputs) or key in self.writes:
                raise AuditError(f"工作表 {key[0]}!{key[1]} 超出 XLS 模板批准的输入位置或重复写入。")
            self.writes[key] = value if isinstance(value, str) else float(value)

    def expand_detail(self, spec, last, added):
        if added > 0:
            if spec.role != "detail" or self.insertion is not None:
                raise AuditError("XLS 扩行须在批准的明细范围内一次完成。")
            self.insertion = RowInsertion(spec.name, last, added)
        return last + max(added, 0)

    def apply(self):
        require_excel_writer()
        plan = self.stage.with_name("plan.json")
        sheets = [spec for spec in self.blueprint.sheets if spec.source == "template"]
        plan.write_text(json.dumps({
            "sheets": [spec.name for spec in sheets],
            "headers": [(spec.name, area.coord, labels)
                        for spec in sheets for area, labels in spec.headers],
            "protected": [(spec.name, area.coord) for spec in sheets for area in spec.protected_formulas],
            "writes": [(sheet, address, value) for (sheet, address), value in self.writes.items()],
            "insertion": vars(self.insertion) if self.insertion else None,
        }, ensure_ascii=False), encoding="utf-8")
        run_excel_writer("apply_legacy_plan", self.source, plan, self.stage, self.timeout)
        snapshot = json.loads(self.stage.with_suffix(".json").read_text(encoding="utf-8"))
        actual = {(sheet, addr): expression for sheet, addr, expression, _, _ in snapshot}
        caches = {(sheet, addr): Cache(kind, value) for sheet, addr, _, kind, value in snapshot}
        self.calculation = Calculation("xlwings", caches, scan(actual, caches), "Excel 原格式 XLS 保存并重新打开")
        return actual

    def finish(self, calculation):
        self.blueprint.validate(self.book, source="report")
        self.book.save(self.report_path)
        return self.stage


@dataclass
class WorkbookSnapshot:
    layout: tuple
    cells: dict
    formulas: dict


class SheetLayout(NamedTuple):
    name: str
    visible: int
    used: str
    heights: tuple
    widths: tuple
    merges: frozenset
    links: tuple
    shapes: tuple
    comments: tuple


def local_layout(sheet):
    area = sheet.used_range
    native = area.api
    return SheetLayout(
        sheet.name, sheet.api.Visible, area.address,
        tuple(row.RowHeight for row in native.Rows),
        tuple(column.ColumnWidth for column in native.Columns),
        frozenset(cell.MergeArea.Address for row in native.Rows if row.MergeCells is not False
                  for cell in row.Cells if cell.MergeCells),
        tuple((link.Range.Address, link.Address, link.SubAddress) for link in sheet.api.Hyperlinks),
        tuple((shape.Name, shape.Type, shape.TopLeftCell.Address, shape.BottomRightCell.Address)
              for shape in sheet.api.Shapes if shape.Type != 4),
        # Excel positions note callouts independently during a row insert. Verify
        # each note's host cell, content and presentation on the new row instead.
        tuple((note.Parent.Address, note.Author, note.Text(), note.Visible, note.Shape.Width, note.Shape.Height)
              for note in sheet.api.Comments),
    )


def read_snapshot(book, write_keys):
    layout = (
        book.api.FileFormat,
        tuple((name.Name, name.RefersTo, name.Visible) for name in book.api.Names),
        tuple(local_layout(sheet) for sheet in book.sheets),
        tuple((name, address, book.sheets[name].range(address).number_format) for name, address in write_keys),
    )
    cells, formulas = {}, {}
    for sheet in book.sheets:
        area = sheet.used_range
        expressions, values = area.api.Formula, area.api.Value2
        for row, (expressions_row, values_row) in enumerate(zip(expressions, values, strict=True), area.row):
            for column, (expression, value) in enumerate(zip(expressions_row, values_row, strict=True), area.column):
                address = f"{get_column_letter(column)}{row}"
                if expression in (None, "") and value is None:
                    continue
                key = sheet.name, address
                cells[key] = value
                if isinstance(expression, str) and expression.startswith("=") and area.sheet.range(address).api.HasFormula:
                    formulas[key] = expression
    return WorkbookSnapshot(layout, cells, formulas)


def verify_snapshot(before, after, writes):
    if before.layout != after.layout or before.formulas != after.formulas:
        raise ValueError("XLS layout, original formulas or defined names differ after reopening.")
    edited_sheets = {name for name, _ in writes}
    formula_results = {key for key in before.formulas if key[0] in edited_sheets}
    expected = (before.cells | writes).keys() - formula_results
    actual = after.cells.keys() - formula_results
    if expected != actual or any(after.cells[key] != writes.get(key, before.cells.get(key)) for key in expected):
        raise ValueError("XLS cells outside approved inputs or allowed formula results changed.")


def formula_cache(value):
    # Excel Value2 uses a COM error integer and doubles for ordinary numeric cells.
    if type(value) is int and value < -2_000_000_000:
        return "e", str(value)
    if type(value) is bool:
        return "b", str(int(value))
    if isinstance(value, (float, int)):
        # Use the workbook engine's decimal precision for the cent-level gates.
        # The raw Value2 results are also compared exactly after reopening.
        return "n", format(value, ".15g")
    return "str", value if value is not None else ""


def extended_merges(layout, insertion):
    model = insertion.first - 1
    model_merges = [area for area in layout.merges if (bounds := CellRange(area)).min_row == bounds.max_row == model]
    return {move_formula_rows(layout.name, "=" + area, layout.name, lambda row: row + delta)[1:]
            for delta in range(1, insertion.count + 1) for area in model_merges}


def expand_original_detail(book, baseline, insertion):
    sheet = book.sheets[insertion.sheet]
    first, last = insertion.first, insertion.first + insertion.count - 1
    model = first - 1
    if sheet.used_range.last_cell.row + insertion.count > 65_536:
        raise ValueError("XLS detail exceeds the BIFF8 row limit.")
    serial = baseline.cells[insertion.sheet, f"A{first}"]
    if serial != baseline.cells[insertion.sheet, f"A{model}"] + 1:
        raise ValueError("The reviewed model row is missing its original ordinal.")
    interval = sheet.range(f"{first}:{last}")
    interval.insert("down", "format_from_left_or_above")
    original_layout = next(layout for layout in baseline.layout[2] if layout.name == insertion.sheet)
    for address in sorted(extended_merges(original_layout, insertion)):
        area = sheet.range(address)
        if area.api.MergeCells is False:
            area.api.Merge()
        elif area[0, 0].api.MergeArea.Address != address:
            raise ValueError("The inserted XLS row has an unexpected merge.")
    sheet.range(f"A{first}:A{last + 1}").api.Value2 = tuple((serial + i,) for i in range(insertion.count + 1))

    copied = {}
    for (name, address), formula in baseline.formulas.items():
        row, column = coordinate_to_tuple(address)
        if name != insertion.sheet or row != model:
            continue
        letter = get_column_letter(column)
        translator = Translator(insertion.formula(name, formula), origin=address)
        series = {f"{letter}{r}": translator.translate_formula(f"{letter}{r}") for r in range(first, last + 1)}
        set_native_formula(sheet.range(f"{letter}{first}:{letter}{last}"),
                           tuple((value,) for value in series.values()), True)
        copied.update(((name, key), value) for key, value in series.items())
    # Re-entering formulas can auto-fit a relocated template row in Excel.
    for row, expected in zip(sheet.used_range.api.Rows, insertion.expanded_heights(original_layout), strict=True):
        if row.RowHeight != expected:
            row.RowHeight = expected
    return copied


def verify_insertion(baseline, expanded, insertion, copied):
    def moved_key(key):
        name, address = key
        return (name, insertion.address(address)) if name == insertion.sheet else key

    expected_formulas = {moved_key(key): insertion.formula(key[0], formula)
                         for key, formula in baseline.formulas.items()} | copied
    if expected_formulas != expanded.formulas:
        raise ValueError("Expanded XLS formulas or references differ from the template pattern.")

    serial = baseline.cells[insertion.sheet, f"A{insertion.first}"]
    expected_cells = {moved_key(key): value for key, value in baseline.cells.items()}
    expected_cells.update({(insertion.sheet, f"A{insertion.first + i}"): serial + i
                           for i in range(insertion.count + 1)})
    recalc_keys = {key for key in expected_formulas if key[0] == insertion.sheet}
    const_keys = expected_cells.keys() - recalc_keys
    if const_keys != expanded.cells.keys() - recalc_keys or any(
            expected_cells[key] != expanded.cells[key] for key in const_keys):
        raise ValueError("XLS expansion changed original values outside the detail ordinals.")

    variant, names, layouts, _ = baseline.layout
    new_variant, new_names, new_layouts, _ = expanded.layout
    if variant != new_variant or tuple((name, insertion.formula("", expr), visible) for name, expr, visible in names) != new_names:
        raise ValueError("XLS insertion changed original names or print references unexpectedly.")
    for previous, current in zip(layouts, new_layouts, strict=True):
        if previous.name == insertion.sheet:
            name, visible, used, _, widths, merges, links, shapes, comments = previous
            heights = insertion.expanded_heights(previous)
            copied_merges = extended_merges(previous, insertion)
            previous = SheetLayout(
                name, visible, insertion.address(used), heights,
                widths, frozenset(insertion.address(area) for area in merges) | copied_merges,
                tuple((insertion.address(area), path, dest) for area, path, dest in links),
                tuple((name, kind, insertion.address(start), insertion.address(end)) for name, kind, start, end in shapes),
                tuple((insertion.address(address), *attrs) for address, *attrs in comments),
            )
        if previous != current:
            changed = [field for field, old, new in zip(SheetLayout._fields, previous, current, strict=True)
                       if old != new]
            raise ValueError(f"XLS insertion changed worksheet layout fields {changed} outside the row extension.")


def apply_legacy_plan(app, book, payload, destination):
    plan = json.loads(payload.read_text(encoding="utf-8"))
    if [sheet.name for sheet in book.sheets] != plan["sheets"]:
        raise ValueError("XLS sheet order differs from the blueprint.")
    for name, address, headers in plan["headers"]:
        if book.sheets[name].range(address).options(ndim=2).value != [headers]:
            raise ValueError("XLS headers differ from the blueprint.")

    writes = {(sheet, address): value for sheet, address, value in plan["writes"]}
    insertion = RowInsertion(**plan["insertion"]) if plan["insertion"] else None
    original = read_snapshot(book, () if insertion else writes)
    for name, region in plan["protected"]:
        for row, col in CellRange(region).cells:
            if (name, f"{get_column_letter(col)}{row}") not in original.formulas:
                raise ValueError("A protected XLS cell is missing its original formula.")
    if insertion is not None:
        copied = expand_original_detail(book, original, insertion)
        baseline = read_snapshot(book, writes)
        verify_insertion(original, baseline, insertion, copied)
    else:
        baseline = original
    for (sheet, address), value in writes.items():
        cell = book.sheets[sheet].range(address)
        if cell.api.MergeCells or cell.api.HasFormula or cell.api.Value2 is not None:
            raise ValueError("XLS input is not a blank, unmerged, non-formula cell.")
        cell.api.Value2 = excel_literal(value)

    app.calculation = "automatic"
    app.api.CalculateFullRebuild()
    calculated = read_snapshot(book, writes)
    book.api.SaveCopyAs(str(destination))
    app.calculation = "manual"
    saved_book = open_book(app, destination)
    try:
        saved = read_snapshot(saved_book, writes)
    finally:
        saved_book.close()

    verify_snapshot(baseline, saved, writes)
    if calculated != saved:
        raise ValueError("XLS formulas, layout, or computed values differ after reopening.")
    result = [(name, address, formula, *formula_cache(saved.cells[name, address]))
              for (name, address), formula in saved.formulas.items()]
    destination.with_suffix(".json").write_text(json.dumps(result, ensure_ascii=False), encoding="utf-8")

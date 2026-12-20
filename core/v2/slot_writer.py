"""Synthetic single-region acceptance for explicitly bound detail rows. No header inference."""
from contextlib import closing
from copy import copy
from io import BytesIO
import re

from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries

from core.recalc import formulas, read_caches
from core.v2.boundary import digest, require
from core.v2.formula import ADDRESS, REF, TOTAL
from core.v2.templates import LABELS, MONEY, open_template, render


def bind(sheet, spec):
    require(set(spec) == {"sheet", "dataset", "start_row", "template_end_row", "total_row",
                          "allow_insert", "columns", "protected_formula_cols", "verify_totals"}
            and spec["dataset"] == "detail" and type(spec["allow_insert"]) is bool)
    start, last, total = (spec[k] for k in ("start_row", "template_end_row", "total_row"))
    require(all(type(n) is int for n in (start, last, total))
            and 1 <= start <= last == total-1 and total == sheet.max_row,
            "仅接受单个末尾合计区。")
    inputs, protected, totals = spec["columns"], spec["protected_formula_cols"], spec["verify_totals"]
    require(type(inputs) is dict and inputs.keys() <= LABELS.keys() and inputs.keys() & {"code", "name", "aux"}
            and type(protected) is list and type(totals) is dict and totals
            and set(protected) <= totals.keys() and len(set(protected)) == len(protected)
            and set(protected).isdisjoint(inputs.values()) and set(totals.values()) <= MONEY)
    columns = {**inputs, **{totals[col]: col for col in protected}}
    require(len(columns) == len(inputs)+len(protected) == len(set(columns.values()))
            and {col: key for key, col in columns.items() if key in MONEY} == totals)
    for col in columns.values():
        require(type(col) is str and re.fullmatch("[A-Z]{1,3}", col)
                and column_index_from_string(col) <= sheet.max_column)
    for row in sheet.iter_rows(min_row=start, max_row=last):
        for cell in row:
            letter = get_column_letter(cell.column)
            require((cell.data_type == "f" if letter in protected else cell.value is None)
                    and cell.coordinate not in sheet.merged_cells, "槽位含已有数据、合并或保护公式不符。")
    for col in totals:
        cell = sheet[f"{col}{total}"]
        match = TOTAL.fullmatch(cell.value[1:]) if cell.data_type == "f" else None
        index = column_index_from_string(col)
        require(match and range_boundaries(":".join(match.groups())) == (index, start, index, last),
                "原合计未完整覆盖授权区域。")
    return {key: column_index_from_string(col) for key, col in columns.items()}


def expand(book, sheet, spec, count):
    total = spec["total_row"]
    require(spec["allow_insert"] and not sheet.auto_filter.ref and not sheet.print_area
            and not sheet.print_title_rows and not sheet.print_title_cols
            and (total+count)*sheet.max_column <= 500000
            and not any(area.max_row >= total for area in sheet.merged_cells.ranges)
            and not any(i >= total for i in sheet.row_dimensions), "当前区域不允许安全扩行。")
    moves = {}
    for (name, addr), formula in formulas(book).items():
        require(isinstance(formula, str))
        ref = REF.fullmatch(formula[1:])
        if ref:
            owner = ref[1] or ref[2] or name
            if owner == sheet.title:
                row = int(re.search(r"\d+$", ref[3])[0])
                require(row <= total, "引用越出可扩展区。")
                if row == total:
                    moves[name, addr] = re.sub(r"\d+$", str(total+count), formula)
        else:
            match = TOTAL.fullmatch(formula[1:])
            require(match, "复杂公式需独立原生验收。")
            if name == sheet.title:
                require(addr in {f"{col}{total}" for col in spec["verify_totals"]}, "还有未绑定的汇总公式。")
                moves[name, addr] = re.sub(r"\d+\)$", f"{total+count-1})", formula)
    for (name, addr), formula in moves.items():
        book[name][addr] = formula
    sheet.insert_rows(total, count)
    for row in range(total, total+count):
        for cell in sheet[total-1]:
            target = sheet.cell(row, cell.column)
            target._style = copy(cell._style)
            if cell.data_type == "f":
                target.value = Translator(cell.value, origin=cell.coordinate).translate_formula(target.coordinate)


def stage_slots(blob, sha256, config, schedules, scratch):
    """Require explicit totals and cross-sheet control cells. Return only a staged copy."""
    require(digest(blob) == sha256 and set(config) == {"mode", "bindings", "verify_cells"}
            and config["mode"] == "slots" and len(config["bindings"]) == 1 and config["verify_cells"])
    spec, = config["bindings"]
    with closing(open_template(blob)) as book:
        sheets = book.sheetnames
        require(spec["sheet"] in sheets)
        sheet = book[spec["sheet"]]
        require(sheet.sheet_state == "visible")
        columns = bind(sheet, spec)
        extra = len(schedules["detail"]) - (spec["total_row"]-spec["start_row"])
        if extra > 0:
            expand(book, sheet, spec, extra)
        total = spec["total_row"] + max(extra, 0)
        plan = {"sheets": {sheet.title: {"start": spec["start_row"], "total": total, "columns": columns,
                                          "kind": "detail", "class": "A"}}}
        checks = {}
        for item in config["verify_cells"]:
            require(set(item) == {"sheet", "cell", "expected"} and item["sheet"] in sheets
                    and item["sheet"] != sheet.title and re.fullmatch(ADDRESS, item["cell"])
                    and item["expected"] in {"summary." + key for key in MONEY})
            field = item["expected"].split(".")[1]
            values = [getattr(row, field) for row in schedules["summary"]]
            cell = book[item["sheet"]][item["cell"]]
            key = item["sheet"], cell.coordinate
            require(values and None not in values and cell.data_type == "f" and key not in checks)
            checks[key] = sum(values)
        buffer = BytesIO()
        book.save(buffer)
        expected = formulas(book)
    path, _, _ = render(buffer.getvalue(), plan, schedules, scratch)
    caches = read_caches(path, expected, require_exact=True)
    require(all(caches[key].number() == value for key, value in checks.items()), "导引控制格与账表不符。")
    return path

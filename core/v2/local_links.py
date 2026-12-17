"""Prove a small subset of BIFF dependencies without opening the workbook in Excel.

Only inspect tokens. Never execute formulas, dereference external sources, or edit
the file. An unproved expression stops the check, including any indirect formula.
"""
import struct

from python_calamine import CalamineWorkbook

from core.v2.boundary import digest, require
from core.v2.report_items import canonical
from core.v2.trial_scan import biff


def rollforward(tokens, key, cols):
    """Prove a same-row opening + debit - credit using regular or shared BIFF8 refs."""
    i, row, col = key
    expr = tokens[key]
    shared = expr[:1] == b"\x01"
    if shared:
        r, c = struct.unpack("<HH", expr[1:])
        end, right, expr = tokens["shared", i, r, c]
        require(r <= row-1 <= end and c <= col-1 <= right)
    require(len(expr) == 17 and expr[10] == 3 and expr[16] == 4, "非简单借增贷减公式")
    for pos, field in ((0, "opening"), (5, "debit"), (11, "credit")):
        op, rr, cc = struct.unpack_from("<BHH", expr, pos)
        if shared:
            require(op in (0x2c, 0x4c, 0x6c))
            if cc & 0x8000:
                rr = (row-1+rr) % 65536
            if cc & 0x4000:
                cc = (col-1+cc) % 256
        else:
            require(op in (0x24, 0x44, 0x64))
        require(rr+1 == row and (cc & 0x3fff)+1 == cols[field], "滚转引用错位")


def subtotal(expr, first, total, col, *, tokens=None, sheet=None):
    """Check the exact area of a BIFF SUM, including shared relative areas."""
    shared = expr[:1] == b"\x01"
    if shared:
        require(tokens is not None and sheet is not None and len(expr) == 5)
        anchor = struct.unpack_from("<HH", expr, 1)
        key = ("shared", sheet, *anchor)
        require(key in tokens)
        last, right, expr = tokens[key]
        require(anchor[0] <= total-1 <= last and anchor[1] <= col-1 <= right)
    require(len(expr) == 13 and expr[0] == (0x2d if shared else 0x25) and
            (expr[9:11] == b"\x19\x10" or
             expr[9] in (0x22, 0x42, 0x62) and expr[10:] == b"\x01\x04\x00"), "非单区 SUM")
    r, end, c, right = struct.unpack_from("<HHHH", expr, 1)
    if shared:
        if c & 0x8000:
            r = (total-1+r) % 65536
        if right & 0x8000:
            end = (total-1+end) % 65536
        if c & 0x4000:
            c = (col-1+c) % 256
        if right & 0x4000:
            right = (col-1+right) % 256
    require((r+1, end+1, (c & 0x3fff)+1, (right & 0x3fff)+1) == (first, total-1, col, col),
            "小计范围不一致")


def verify_chain(path, entry, sample):
    """Trace synthetic balances by component name. Return no original cell contents."""
    require(entry["format"] == ".xls" and digest(path.read_bytes()) == entry["sha256"])
    links, tokens = {}, {}
    _, formulas = biff(path, links, tokens)
    sections = entry["sections"]
    rows = {canonical(r.name): r for r in sample["detail"]}
    require(sections and len(rows) == len(sample["detail"]) == len(sections)
            and entry["item"] == sample["mapping"]["item"]
            and set(rows) == {s["component"] for s in sections})
    checks = []
    with CalamineWorkbook.from_path(path) as book:
        for s in sections:
            i, start, total, cols = s["detail"], s["first"], s["total"], s["columns"]
            guide = entry["sheets"][s["guide"]]["columns"]
            values = book.get_sheet_by_index(i).to_python(skip_empty_area=False)
            require(set(cols) == {"opening", "debit", "credit", "closing"} and total > start)
            for r in range(start, total):
                for key in ("opening", "debit", "credit"):
                    c = cols[key]
                    require((i,r,c) not in formulas and values[r-1][c-1] in ("", None), "非空白金额区")
                rollforward(tokens, (i,r,cols["closing"]), cols)
            for col in cols.values():
                subtotal(tokens[i,total,col], start, total, col, tokens=tokens, sheet=i)
            for field in ("opening", "closing"):
                require(links[s["guide"],s["guide_row"],guide[field]] == (i,total,cols[field]))
            rec = rows[s["component"]]
            require(rec.opening + rec.debit - rec.credit == rec.closing)
            checks.append(dict(component=s["component"], code=rec.code, opening=str(rec.opening),
                               debit=str(rec.debit), credit=str(rec.credit), closing=str(rec.closing),
                               roll=total-start, sums=len(cols), links=2))
    require(digest(path.read_bytes()) == entry["sha256"])
    return dict(checks=checks, total=str(sample["summary"].closing))

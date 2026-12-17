"""Read-only template inventory. Only the synthetic trial may use the native path."""
from collections import Counter
from io import BytesIO
from pathlib import Path
import re
import struct
from zipfile import ZipFile

from defusedxml.ElementTree import fromstring
from openpyxl.utils import coordinate_to_tuple
from python_calamine import CalamineWorkbook

from core.recalc import sheet_parts, tag
from core.schema import AuditError
from core.v2.boundary import digest, entries, inspect_xlsx, local, require
from core.v2.regions import detect_region, trace_components
from core.v2.report_items import identity, is_reference
from core.v2.workflow import import_pack


def files(root, groups):
    selected = {}
    for folder in sorted(root.iterdir()):
        m = re.match(r"^\s*(\d+)(?!\d)", folder.name)
        if m and int(m[1]) in groups:
            folder = local(root, folder.name)
            require(folder.is_dir() and int(m[1]) not in selected)
            selected[int(m[1])] = folder
    require(set(selected) == set(groups), "未能唯一定位指定文件夹。")
    for number, folder in sorted(selected.items()):
        stack = [folder]
        while stack:
            for item in sorted(stack.pop().iterdir()):
                if is_reference(item.relative_to(root)):
                    continue
                p = local(root, item.relative_to(root).as_posix())
                if p.is_dir():
                    stack.append(p)
                else:
                    yield number, p


def biff(path, links=None, expressions=None):
    """Read BIFF8 metadata, without launching Excel. Uncertain structures are scan-only."""
    import pythoncom
    storage = pythoncom.StgOpenStorage(str(path), None, 32)
    risk, formulas = set(), set()
    for obj in storage.EnumElements():
        if obj[1] != 2 or not (obj[0].startswith("\x05") or obj[0] in ("Workbook", "\x01CompObj", "ETExtData")):
            risk.add("对象或未知存储")
    buf = storage.OpenStream("Workbook", None, 16, 0).Read(20_000_001)
    require(len(buf) <= 20_000_000 and buf[:2] == b"\x09\x08")
    pos, sheet = 0, -1
    sources, xti, offsets = [], [], {}
    current = None
    while pos+4 <= len(buf):
        offset = pos
        record, length = struct.unpack_from("<HH", buf, pos)
        if not record and not length:
            break
        pos += 4
        part = buf[pos:pos+length]
        require(len(part) == length)
        pos += length
        if record == 0x809:
            if part[2:4] == b"\x10\x00":
                sheet += 1
                current = offsets.get(offset)
                if current is None:
                    risk.add("表序无法核实")
            elif part[2:4] != b"\x05\x00":
                risk.add("非普通工作表")
        if record == 6:
            row, col = struct.unpack_from("<HH", part)
            key = (sheet if current is None else current, row+1, col+1)
            formulas.add(key)
            if expressions is not None:
                size = struct.unpack_from("<H", part, 20)[0]
                require(22+size <= len(part))
                expressions[key] = part[22:22+size]
            # Only one ptgRef3d operand. Never resolve an external target.
            if (links is not None and current is not None and len(part) >= 29
                    and struct.unpack_from("<H", part, 20)[0] == 7 and part[22] in (0x3a, 0x5a, 0x7a)):
                ref, rr, cc = struct.unpack_from("<HHH", part, 23)
                if ref < len(xti):
                    source, first, last = xti[ref]
                    if source < len(sources) and sources[source] and first == last and first < len(offsets):
                        links[key] = (first, rr+1, (cc & 0x3fff)+1)
        if record == 0x4bc and expressions is not None and current is not None:
            r1, r2, c1, c2, size = struct.unpack_from("<HHBB2xH", part)
            require(10+size <= len(part))
            expressions["shared", current, r1, c1] = (r2, c2, part[10:10+size])
        if record == 0x85:
            offsets[struct.unpack_from("<I", part)[0]] = len(offsets)
        if record == 0x1ae:
            sources.append(part[2:4] == b"\x01\x04")
        if record == 0x17 and len(part) >= 2:
            count = struct.unpack_from("<H", part)[0]
            if 2+6*count == len(part):
                xti.extend(struct.iter_unpack("<HHH", part[2:]))
        if record == 0x1ae and part[2:4] != b"\x01\x04":
            risk.add("外部引用")
        if record == 0x1b8 and (len(part)<32 or part[28] & 1):
            risk.add("外部超链接")
        if record in (0x2f, 0xd3, 0x23, 0xdc, 0x1ad, 0x1b5, 0x1b9, 0x802, 0x803, 0x804, 0x876):
            risk.add("活动内容或数据连接")
        if record == 0x85 and part[5] != 0:
            risk.add("非普通工作表")
        if record == 0x18 and (part[0] & 0x0e):
            risk.add("宏或函数名称")
        if record == 0x5d and struct.unpack_from("<H", part, 4)[0] not in (25,):
            risk.add("图形或控件")
    return risk, formulas


def xml_scan(blob):
    risk, formulas = set(), set()
    try:
        inspect_xlsx(BytesIO(blob))
    except AuditError:
        risk.add("外部引用或活动内容")
    with ZipFile(BytesIO(blob)) as z:
        list(entries(z))
        for i, part in enumerate(sheet_parts(z).values()):
            tree = fromstring(z.read(part))
            for c in tree.iter(tag("c")):
                if c.find(tag("f")) is not None:
                    formulas.add((i, *coordinate_to_tuple(c.get("r"))))
    return risk, formulas


def baseline(root, relative):
    """Run the unmodified V2 import gate one file at a time."""
    try:
        import_pack(root, [relative], lambda *_: "ALL")
        return "通过导入"
    except AuditError as exc:
        if relative.lower().endswith(".xls"):
            return "旧版 XLS 跳过"
        if "没有确认" in str(exc):
            return "无匹配页"
        return "结构或安全限制"
    except Exception:
        return "导入失败"


def inspect(root, group, path):
    suffix = path.suffix.lower()
    rel = path.relative_to(root).as_posix()
    item = dict(group=group, file=rel, format=suffix, sheets=[], risks=[], baseline="非工作簿")
    if suffix not in (".xls", ".xlsx") or path.name.startswith("~$"):
        return item
    require(path.stat().st_size < 20_000_000)
    blob = path.read_bytes()
    item.update(sha256=digest(blob), baseline=baseline(root, rel))
    links = {}
    try:
        risks, formulas = biff(path, links) if suffix == ".xls" else xml_scan(blob)
    except Exception:
        risks, formulas = {"无法验证文件结构"}, set()
    item["formulas"] = len(formulas)
    item["index"], item["item"] = identity(rel)
    tables = {}
    with CalamineWorkbook.from_filelike(BytesIO(blob)) as book:
        for i, meta in enumerate(book.sheets_metadata):
            sheet = book.get_sheet_by_index(i)
            result = {"name": meta.name, "index": i}
            if sheet.total_width > 256 or sheet.total_height > 10000 or sheet.total_height*sheet.total_width > 300000:
                result.update(role="unknown", reason="超过结构扫描范围")
                risks.add("超大区域")
            else:
                grid = sheet.to_python(skip_empty_area=False)
                merged = [(r+1,c+1,y+1,x+1) for (r,c),(y,x) in (sheet.merged_cell_ranges or [])]
                coords = {(r,c) for k,r,c in formulas if k == i}
                result.update(detect_region(meta.name, grid, coords, merged,
                                            visible=str(meta.visible).endswith(".Visible")))
                if result["role"] in ("detail", "guide"):
                    tables[i] = grid
            item["sheets"].append(result)
    item["sections"] = trace_components(item["item"], item["sheets"], tables, links, formulas)
    item["risks"] = sorted(risks)
    require(digest(path.read_bytes()) == item["sha256"])
    return item


def inventory(root, groups):
    records = []
    for group, p in files(root, groups):
        try:
            entry = inspect(root, group, p)
        except Exception as e:
            entry = dict(group=group, file=p.relative_to(root).as_posix(), format=p.suffix.lower(),
                         baseline="导入失败", sheets=[], risks=["扫描失败"], error=type(e).__name__)
        records.append(entry)
    return records


def metrics(items):
    return {
        "baseline": dict(Counter(i["baseline"] for i in items)),
        "pages": dict(Counter(s["role"] for i in items for s in i["sheets"])),
        "candidates": sum(any("inputs" in s for s in i["sheets"]) for i in items),
        "native": sum(not i["risks"] and any("inputs" in s for s in i["sheets"]) for i in items),
        "blocked": dict(Counter(r for i in items if any("inputs" in s for s in i["sheets"]) for r in i["risks"])),
        "results": dict(Counter(s["reason"] for i in items for s in i["sheets"])),
        "scan_errors": dict(Counter(i["error"] for i in items if "error" in i)),
    }

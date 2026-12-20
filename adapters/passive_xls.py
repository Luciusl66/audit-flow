"""Strict BIFF8 value-export subset. Never trust a cached value as proof of purity."""
from io import BytesIO
from struct import unpack_from

from python_calamine import CalamineWorkbook

from core.schema import AuditError
from core.v2.boundary import require


UNSAFE = "旧版 XLS 结构、公式或活动内容无法核实，请重新导出纯值 XLSX 或 CSV。"
END = 0xFFFFFFFE


def workbook_stream(blob):
    """Accept simple v3 compound files with a regular, unambiguous Workbook stream."""
    require(len(blob) >= 512 and len(blob) % 512 == 0 and blob[:8] == bytes.fromhex("D0CF11E0A1B11AE1")
            and unpack_from("<HHHH", blob, 26) == (3, 0xfffe, 9, 6), UNSAFE)
    count, first_dir = unpack_from("<II", blob, 44)
    require(0 < count <= 109 and unpack_from("<I", blob, 56)[0] == 4096
            and unpack_from("<II", blob, 68) == (END, 0), UNSAFE)
    visited = set()

    def sector(i):
        require(i < len(blob)//512-1 and i not in visited, UNSAFE)
        visited.add(i)
        return blob[(i+1)*512:(i+2)*512]

    fat = []
    for i in unpack_from(f"<{count}I", blob, 76):
        fat.extend(unpack_from("<128I", sector(i)))

    def chain(start, limit):
        data = bytearray()
        while start != END:
            require(start < len(fat) and len(data) < limit, UNSAFE)
            data.extend(sector(start))
            start = fat[start]
        return data

    directory = chain(first_dir, 65536)
    require(directory[66] == 5, UNSAFE)
    stream = None
    for pos in range(128, len(directory), 128):
        if not directory[pos+66]:
            continue
        length = unpack_from("<H", directory, pos+64)[0]
        require(2 <= length <= 64 and directory[pos+66] == 2, UNSAFE)
        name = directory[pos:pos+length].decode("utf-16-le")
        if name in ("\x05SummaryInformation\0", "\x05DocumentSummaryInformation\0"):
            continue
        require(name == "Workbook\0" and stream is None, UNSAFE)
        start, size = unpack_from("<IQ", directory, pos+116)
        require(4096 <= size <= len(blob), UNSAFE)
        stream = chain(start, size)
        require(size <= len(stream) < size+512, UNSAFE)
        stream = stream[:size]
    require(stream, UNSAFE)
    return stream


# Worksheet values and passive formatting only. In particular no FORMULA,
# BOOLERR, merged cells, external references, named formulas, macros or objects.
VALUES = {0x203, 0x204, 0x201, 0x27e, 0xbd, 0xbe, 0xfd}
PASSIVE = {
    0x42, 0x22, 0x3d, 0x31, 0x41e, 0xe0, 0x293, 0x92, 0xfc, 0x36, 0xff,
    0x200, 0x208, 0x20b, 0xd7, 0x23e, 0x225, 0x7d, 0x81, 0x80, 0x55, 0x99,
    0x2a, 0x2b, 0x26, 0x27, 0x28, 0x29, 0xa1, 0x1d, 0x14, 0x15, 0x82, 0x83,
    0x84, 0xd, 0xc, 0xf, 0x10, 0x11, 0x5f, 0x12, 0x13, 0x5c, 0x40,
    0xe, 0x19, 0x63, 0x8d, 0x8c, 0x161, 0x160, 0x1af, 0x1b7, 0xe1, 0xc1,
    0xda, 0x9c, 0x9d, 0x13d, 0x1c0, 0x1c1,
}


def inspect_stream(buf):
    pos, section = 0, None
    offsets, seen = set(), set()
    while pos < len(buf):
        if section is None and seen and not any(buf[pos:]):
            break
        record, length = unpack_from("<HH", buf, pos)
        start = pos
        pos += 4 + length
        require(pos <= len(buf) and length <= 8224, UNSAFE)
        part = buf[start+4:pos]
        if record == 0x809:
            version, kind = unpack_from("<HH", part)
            require(section is None and version == 0x600 and kind == (5 if not start else 16), UNSAFE)
            if start:
                require(start in offsets, UNSAFE)
                seen.add(start)
            section = kind
            height = width = 0
        elif record == 0xa:
            require(section and not length, UNSAFE)
            section = None
        elif record == 0x85:
            require(section == 5 and part[5] == 0, UNSAFE)
            offset = unpack_from("<I", part)[0]
            require(offset not in offsets, UNSAFE)
            offsets.add(offset)
        elif record in VALUES:
            require(section == 16, UNSAFE)
            row, col = unpack_from("<HH", part)
            if record in (0xbd, 0xbe):
                col = unpack_from("<H", part, length-2)[0]
            height, width = max(height, row+1), max(width, col+1)
            require(width <= 256 and height*width <= 2_000_000, UNSAFE)
        elif record == 0x200:
            _, rows, _, cols = unpack_from("<IIHH", part)
            require(section == 16 and cols <= 256 and rows*cols <= 2_000_000, UNSAFE)
        else:
            require(section and record in PASSIVE, UNSAFE)
    require(section is None and offsets == seen and 1 <= len(seen) <= 100, UNSAFE)
    return len(seen)


def read_values(path):
    try:
        blob = path.read_bytes()
        require(len(blob) <= 40_000_000, UNSAFE)
        count = inspect_stream(workbook_stream(blob))
        with CalamineWorkbook.from_filelike(BytesIO(blob)) as book:
            require(count == len(book.sheet_names), UNSAFE)
            result = []
            for index in range(count):
                sheet = book.get_sheet_by_index(index)
                height, width = sheet.end or (0, 0)
                require(width < 256 and (height+1)*(width+1) <= 2_000_000 and not sheet.merged_cell_ranges, UNSAFE)
                result.append(sheet.to_python(skip_empty_area=False))
            return result
    except Exception:
        raise AuditError(UNSAFE) from None

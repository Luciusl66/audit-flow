"""Create immutable local packs and atomically publish a validated batch."""
from io import BytesIO
import json
from pathlib import Path, PurePosixPath
from tempfile import TemporaryDirectory
from uuid import uuid4
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from adapters.declarative import adapt
from core.cas_checker import scan_routed
from core.excel_writer import literal
from core.reconcile import gates_passed
from core.v2.boundary import digest, entries, local, require
from core.v2.model import paper, preflight
from core.v2.report_items import aggregate, by_name
from core.v2.templates import C, analyze, render, sources


def encode(data):
    return json.dumps(data, ensure_ascii=False, sort_keys=True, indent=2).encode()


def import_pack(root, names, approve):
    index, skipped = [], []
    stream = BytesIO()
    with ZipFile(stream, "w") as pack:
        for pos, (filename, blob) in enumerate(sources(root, names), 1):
            if filename.lower().endswith(".xls"):
                skipped.append((pos, "旧版 XLS 不自动转换"))
                continue
            if C.search(PurePosixPath(filename).name):
                skipped.append((pos, "检查或程序类工作簿"))
                continue
            plan = analyze(blob, filename)
            if not any(s["class"] == "A" for s in plan["sheets"].values()):
                skipped.append((pos, "无已支持的模板页"))
                continue
            binding = approve(pos, filename, plan)
            if not binding:
                skipped.append((pos, "人工排除"))
                continue
            key = f"{pos}.xlsx"
            pack.writestr(key, blob)
            index.append(dict(key=key, filename=filename, plan=plan, subjects=binding))
        require(index, "没有确认可写的模板。检查表、专项、旧版 XLS 和未知页不自动填充。")
        pack.writestr("manifest.json", encode({"version": 1, "books": index, "skipped": skipped}))
    return stream.getvalue()


def unpack(payload):
    require(len(payload) <= 110_000_000, "模板包过大。")
    with ZipFile(BytesIO(payload)) as archive:
        files = {e.filename for e in entries(archive)}
        raw = archive.read("manifest.json")
        require(len(raw) <= 2_000_000)
        manifest = json.loads(raw)
        require(raw == encode(manifest) and set(manifest) == {"version", "books", "skipped"}
                and manifest["version"] == 1 and 0 < len(manifest["books"]) <= 100)
        require(files == {"manifest.json", *(b["key"] for b in manifest["books"])})
        books = []
        for b in manifest["books"]:
            require(set(b) == {"key", "filename", "plan", "subjects"})
            blob = archive.read(b["key"])
            actual = analyze(blob, b["filename"])
            require(encode(actual) == encode(b["plan"]), "模板或映射版本已变更，须重新导入。")
            require(any(s["class"] == "A" for s in actual["sheets"].values()))
            books.append((b, blob))
    return books, manifest["skipped"]


def table(sheet, rows):
    for i, row in enumerate(rows, 1):
        for j, value in enumerate(row, 1):
            cell = sheet.cell(i, j)
            literal(cell, value)
            if i == 1:
                cell.font = Font(color="FFFFFF", bold=True)
                cell.fill = PatternFill("solid", fgColor="135966")
                sheet.column_dimensions[cell.column_letter].width = 28 if j < 3 else 58
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions


def report(path, imported, gates, audit, ledger, cfg):
    book = Workbook()
    book.active.title = "勾稽结果"
    table(book.active, [("检查", "状态", "核对范围"), *((g.name, g.status, g.scope) for g in gates)])
    table(book.create_sheet("待复核事项"), [("检查", "位置", "事项", "差额", "级别"),
          *((g.name, where, msg, diff, "提示" if warning else "失败")
            for g in gates for where, msg, diff, warning in g.findings)])
    table(book.create_sheet("模板验收"), [("文件序号", "页或范围", "处理结果"), *audit])
    refs = [("来源", "标准行", "原始行", "工作表序号", "字段到列号")]
    for k, lines in imported.lines.items():
        spec = cfg["tables"][k]
        mapping = json.dumps({f: n+1 for f, n in spec["columns"].items()})
        refs.append((k, "映射", "", spec["sheet"]+1, mapping))
        refs.extend((k, i, line) for i, line in enumerate(lines, 2))
        refs.extend((k, "确认排除的汇总行", line) for line in imported.excluded[k])
    table(book.create_sheet("来源行列"), refs)
    table(book.create_sheet("金额守恒"), [("来源", "字段", "独立控制数", "标准合计"),
          *((k, name, total, sum(getattr(r, name) for r in rows))
            for k, rows in (("tb", imported.data.tb), ("gl", imported.data.gl), ("prior", imported.data.prior_tb))
            if rows for name, total in imported.controls[k][1].items())])
    scan_routed(imported.data, tuple(ledger.by_code), complete_vouchers=cfg["complete"]).as_report().write(book)
    book.active = book.sheetnames.index("勾稽结果")
    book.save(path)
    book.close()


def run(root, paths, cfg, payload):
    require(len(set(paths.values())) == len(paths), "须提供独立的账表文件。")
    imported = adapt(paths, cfg)
    ledger, gates = preflight(imported, cfg["complete"])
    books, skipped = unpack(payload)
    audit = [(i, "整本", note) for i, note in skipped]
    covered = set()
    with TemporaryDirectory(dir=root, prefix=".stage-") as tmp:
        stage = Path(tmp)
        batch = stage / "batch"
        batch.mkdir()
        for i, (b, blob) in enumerate(books, 1):
            plan = b["plan"]
            roots = list(ledger.current.roots) if b["subjects"] == "ALL" else b["subjects"]
            mapping = roots if isinstance(roots, dict) else None
            if mapping:
                roots = by_name(ledger, mapping)
                for code in roots:
                    audit.append((i, mapping["item"], f"一级科目 {code} {ledger.name(code)}"))
            require(isinstance(roots, list) and len(set(roots)) == len(roots), "底稿科目范围无效。")
            covered.update(roots)
            schedules = {kind: tuple(paper(ledger, imported.lines, kind, roots)) for kind in ("summary", "detail")}
            if mapping:
                schedules["item"] = (aggregate(mapping["item"], schedules["summary"]),)
            scratch = stage / str(i)
            scratch.mkdir()
            output, count, checks = render(blob, plan, schedules, scratch)
            output.rename(batch / f"{i:03d}_底稿.xlsx")
            audit.append((i, b["filename"], f"回读 {count} 个单元格，校验 {checks} 个公式"))
            for name, spec in plan["sheets"].items():
                audit.append((i, name, spec.get("reason") or
                              f"已映射 {spec.get('kind')}，从第 {spec.get('start')} 行开始"))
        for code in ledger.current.roots.keys() - covered:
            gates[1].add(code, "未纳入所选底稿", warning=True)
        passed = gates_passed(gates)
        report(batch / "勾稽与来源.xlsx", imported, gates, audit, ledger, cfg)
        require(len(encode(cfg)) <= 2_000_000, "配置过大。")
        (batch / "输入.adapter.json").write_bytes(encode(cfg))
        (batch / "模板.afpack").write_bytes(payload)
        (batch / "校验值.txt").write_text(digest(payload) + "  模板.afpack\n"
                                          + digest(encode(cfg)) + "  输入.adapter.json\n", encoding="utf8")
        dest = root / (("批次_" if passed else "待复核_") + uuid4().hex[:12])
        batch.rename(dest)
    return dest, passed

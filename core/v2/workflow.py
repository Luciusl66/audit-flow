"""Create immutable local packs and atomically publish a validated batch."""
from io import BytesIO
import json
from pathlib import Path, PurePosixPath
from tempfile import TemporaryDirectory
from uuid import uuid4
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from adapters.declarative import adapt, table_specs
from core.cas_checker import scan_routed
from core.excel_writer import literal
from core.reconcile import gates_passed
from core.workbook_text import STATUS_TEXT
from core.v2.boundary import digest, entries, local, require
from core.v2.model import paper, preflight
from core.v2.report_items import aggregate, by_name
from core.v2.templates import C, analyze, render, sources
from core.v2.suite import SuitePlan
from core.v2.catalog import ITEMS
from core.v2.suite_writer import publish_suite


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
        positions = [i for i, _ in manifest["skipped"]]
        require(all(type(i) is int for i in positions))
        keys = [b["key"] for b in manifest["books"]] + [f"{i}.xlsx" for i in positions]
        require(len(keys) <= 100 and set(keys) == {f"{i}.xlsx" for i in range(1, len(keys)+1)},
                "模板序号重复或不连续。")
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


def profit_sources(ledger, imported, plan):
    yield ("报表项目", "一级科目", "凭证科目", "辅助核算", "序时账原行", "月份", "发生额口径", "借方", "贷方")
    for line, tx in zip(imported.lines["gl"], ledger.data.gl, strict=True):
        root = ledger.owner(tx.account_code)
        if root not in plan.mapping["roots"]:
            continue
        name = plan.mapping["roots"][root][1]
        if ITEMS[name].profit:
            yield (name, root, tx.account_code, tx.aux_name or None, line, tx.date.month,
                   "剔除损益结转" if tx.is_profit_close else "本期发生", tx.debit, tx.credit)


def report(path, imported, gates, audit, ledger, cfg, suite=None):
    book = Workbook()
    book.active.title = "勾稽结果"
    table(book.active, [("检查", "状态", "核对范围", "异常总数", "展示异常数", "截断提示"),
          *((g.name, STATUS_TEXT[g.status], g.scope, g.failed, len(g.findings)-g.warnings, g.truncation)
            for g in gates)])
    table(book.create_sheet("待复核事项"), [("检查", "位置", "事项", "差额", "级别"),
          *((g.name, where, msg, diff, "提示" if warning else "失败")
            for g in gates for where, msg, diff, warning in g.findings),
          *((g.name, "异常汇总", g.truncation, None, "截断") for g in gates if g.truncation)])
    table(book.create_sheet("模板验收"), [("文件序号", "页或范围", "处理结果"), *audit])
    refs = [("来源", "标准行", "原始行", "工作表序号", "字段到列号")]
    offset = len(imported.lines["tb"])
    for k, _, spec in table_specs(cfg["tables"]):
        lines = imported.lines[k]
        mapping = json.dumps({f: n+1 for f, n in spec["columns"].items()})
        refs.append((k, "映射", "", spec["sheet"]+1, mapping))
        if spec.get("clean"):
            refs.append((k, "清洗配置（列从 0 起）", "", spec["sheet"]+1, json.dumps(spec["clean"], ensure_ascii=False)))
        start = offset + 2 if k.startswith("aux_tb") else 2
        refs.extend((k, i, line) for i, line in enumerate(lines, start))
        refs.extend((k, reason, line) for line, reason in imported.excluded[k].items())
        if k.startswith("aux_tb"):
            offset += len(lines)
    table(book.create_sheet("来源行列"), refs)
    if suite:
        table(book.create_sheet("损益来源"), profit_sources(ledger, imported, suite))
    table(book.create_sheet("金额守恒"), [("来源", "字段", "独立控制数", "标准合计"),
          *((k, name, total, sum(getattr(r, name) for r in rows))
            for k, rows in imported.source_rows.items()
            if rows for name, total in imported.controls[k][1].items())])
    scan_routed(imported.data, tuple(ledger.by_code), complete_vouchers=cfg["complete"]).as_report().write(book)
    book.active = book.sheetnames.index("勾稽结果")
    book.save(path)
    book.close()


def run(root, paths, cfg, payload, *, confirmed_digests=None):
    imported = adapt(paths, cfg)
    require(confirmed_digests is None or imported.digests == confirmed_digests, "预览后账表发生变化，请重新确认。")
    ledger, gates = preflight(imported, cfg["complete"])
    suite = isinstance(payload, SuitePlan)
    books, skipped = ([], []) if suite else unpack(payload)
    audit = [(i, "整本", note) for i, note in skipped]
    covered = set()
    with TemporaryDirectory(dir=root, prefix=".stage-") as tmp:
        stage = Path(tmp)
        batch = stage / "batch"
        batch.mkdir()
        if suite:
            audit = publish_suite(batch, stage, ledger, imported, payload, gates, cfg)
            covered.update(ledger.current.roots)
        for output_no, (b, blob) in enumerate(books, 1):
            i = int(b["key"].removesuffix(".xlsx"))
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
            filename = f"{output_no:03d}_底稿.xlsx"
            output.rename(batch / filename)
            audit.append((i, b["filename"], f"{filename} 回读 {count} 个单元格，校验 {checks} 个公式"))
            for name, spec in plan["sheets"].items():
                audit.append((i, name, spec.get("reason") or
                              f"已映射{'导引' if spec['kind']=='summary' else '明细'}，从第 {spec['start']} 行开始"))
        for code in ledger.current.roots.keys() - covered:
            gates[1].add(code, "未纳入所选底稿", warning=True)
        passed = gates_passed(gates)
        report(batch / "勾稽与来源.xlsx", imported, gates, audit, ledger, cfg, payload if suite else None)
        require(len(encode(cfg)) <= 2_000_000, "配置过大。")
        (batch / "输入.adapter.json").write_bytes(encode(cfg))
        name = "通用映射.json" if suite else "模板.afpack"
        content = encode(payload.mapping) if suite else payload
        require(not suite or len(content) <= 2_000_000, "通用映射过大。")
        (batch / name).write_bytes(content)
        (batch / "校验值.txt").write_text(digest(content) + f"  {name}\n"
                                          + digest(encode(cfg)) + "  输入.adapter.json\n", encoding="utf8")
        dest = root / (("批次_" if passed else "待复核_") + uuid4().hex[:12])
        for number, gate in enumerate(gates, 1):
            if gate.truncation:
                print(f"门禁 {number} {gate.truncation}")
        batch.rename(dest)
    return dest, passed

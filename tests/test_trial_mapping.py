from dataclasses import replace
from decimal import Decimal
from pathlib import Path
import struct
from tempfile import TemporaryDirectory
from unittest import TestCase
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

from core.accounts import Ledger
from core.schema import AuditError, StandardTB, StandardData, ZERO
from core.v2.model import paper
from core.v2.local_links import rollforward, subtotal
from core.v2.regions import detect_region, trace_components
from core.v2.report_items import aggregate, binding, by_name, identity, ordered_rows
from core.v2.trial_data import example
from core.v2.trial_scan import files, inventory, xml_scan
from core.v2.templates import sources
from core.v2.demo import setup
from core.v2.workflow import import_pack, run


def row(code, name, amount, level=1, aux=None):
    return StandardTB(code, name, level, "借", Decimal(amount), ZERO, ZERO, ZERO, Decimal(amount), ZERO, aux)


class ReportItemTest(TestCase):
    def test_index_collision_children_and_auxiliary_never_double_counted(self):
        rows = (row("1001", "库存现金", "12.34"),
                row("1002", "银行存款", "210.00"),
                row("1002.01", "活期存款", "210.00", 2),
                row("1002.01", "活期存款", "110.00", 2, "合成甲"),
                row("1002.01", "活期存款", "100.00", 2, "合成乙"),
                row("1012", "其他货币资金", "7.66"),
                row("9088", "合成无关项目", "50000"))
        ledger = Ledger(StandardData(rows, ()))
        idx, name = identity("9088 货币资金导引表.xls")
        self.assertEqual((idx, name), ("9088", "货币资金"))
        roots = by_name(ledger, binding(name, ["库存现金", "银行存款", "其他货币资金"]))
        self.assertEqual(roots, ["1001", "1002", "1012"])
        for kind in ("summary", "detail"):
            entries = tuple(paper(ledger, {"tb": list(range(2, 9))}, kind, roots))
            self.assertEqual(aggregate(name, entries).closing, Decimal("230.00"))
            self.assertIsNone(aggregate(name, entries).prior)

    def test_same_names_after_renumbering_and_ambiguous_or_missing(self):
        one = example("货币资金", 0)
        two = example("货币资金", 1)
        self.assertTrue(set(one["roots"]).isdisjoint(two["roots"]))
        self.assertEqual(one["mapping"], two["mapping"])
        self.assertEqual(one["summary"].closing * 2, two["summary"].closing)
        first = row("701", "银行存款", "20")
        for tb in [(first, replace(first, account_code="702")), (replace(first, account_name="银行存款准备"),)]:
            with self.assertRaises(AuditError):
                by_name(Ledger(StandardData(tb, ())), binding("货币资金", ["银行存款"]))

    def test_name_only_guide_uses_reporting_total_without_firm_code(self):
        with TemporaryDirectory() as td:
            root = Path(td).resolve()
            paths, cfg = setup(root)
            source = root / "合成导引表.xlsx"
            book = Workbook()
            book.active.title = "导引表"
            book.active.append(["项目名称", "期初余额", "期末未审数"])
            book.save(source)
            book.close()
            pack = import_pack(root, [source.name], lambda *_: binding("货币资金", ["银行存款"]))
            dest, passed = run(root, paths, cfg, pack)
            self.assertTrue(passed)
            result = load_workbook(dest / "001_底稿.xlsx")
            self.assertEqual(list(result.active.values)[1], ("货币资金", 100, 150))
            result.close()

    def test_fixed_project_and_internal_number_are_preserved(self):
        with TemporaryDirectory() as td:
            root = Path(td).resolve()
            paths, cfg = setup(root)
            source = root / "任意名称.xlsx"
            book = Workbook()
            book.active.title = "审定表"
            book.active.append(["科目编码", "项目", "期初余额", "期末余额"])
            book.active.append(["9088", "货币资金"])
            book.active.append(["合计", None, "=SUM(C2:C2)", "=SUM(D2:D2)"])
            book.save(source)
            book.close()
            pack = import_pack(root, [source.name], lambda *_: binding("货币资金", ["银行存款"]))
            dest, passed = run(root, paths, cfg, pack)
            self.assertTrue(passed)
            result = load_workbook(dest / "001_底稿.xlsx", data_only=True)
            self.assertEqual(list(result.active.values)[1], ("9088", "货币资金", 100, 150))
            result.close()

    def test_named_rows_reordered_extra_duplicate_or_incomplete(self):
        sample = example("合成项目", 0, components=["合成甲", "合成乙"])
        rows = {"item": (sample["summary"],), "summary": sample["detail"]}
        self.assertEqual(ordered_rows(["合成乙", "合成甲"], rows), tuple(reversed(sample["detail"])))
        for labels in (["合成甲", "合成甲"], ["合成甲"], ["合成甲", "未知"], ["合成甲", None]):
            with self.assertRaises(AuditError):
                ordered_rows(labels, rows)

    def test_credit_normal_expanded_ledger(self):
        sample = example("合成负债", 1, children=3, credit_normal=True)
        self.assertEqual(len(sample["detail"]), 3)
        for rec in [*sample["detail"], sample["summary"]]:
            self.assertEqual(rec.opening + rec.credit - rec.debit, rec.closing)


class RegionTests(TestCase):
    def test_reference_tables_are_not_independent_targets(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp).resolve()
            folder = root / "1 合成报表"
            folder.mkdir()
            (folder / "参考 表格").mkdir()
            (folder / "参考 表格" / "明细.xlsx").touch()
            (folder / "合成参考表.xls").touch()
            main = folder / "基础表格.xlsx"
            main.touch()
            self.assertEqual(list(files(root, [1])), [(1, main)])
            self.assertEqual(list(sources(root, [folder.name])), [(main.relative_to(root).as_posix(), b"")])
            with ZipFile(root / "test.zip", "w") as z:
                z.writestr("参考表格/明细.xlsx", b"skip")
                z.writestr("合成参考表.xlsx", b"skip")
                z.writestr("合同履约成本基础表格.xlsx", b"keep")
            self.assertEqual(list(sources(root, ["test.zip"])), [("合同履约成本基础表格.xlsx", b"keep")])

    def test_ooxml_inventory_only_reads_formula_coordinates(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp).resolve()
            folder = root / "1 合成"
            folder.mkdir()
            path = folder / "合成余额明细表.xlsx"
            book = Workbook()
            book.active.title = "余额明细表"
            book.active.append(["科目编码", "期末余额"])
            book.active["A4"], book.active["B4"] = "合计", "=SUM(B2:B3)"
            book.save(path)
            book.close()
            before = path.read_bytes()
            self.assertEqual(xml_scan(before), (set(), {(0, 4, 2)}))
            item, = inventory(root, [1])
            self.assertEqual((item["risks"], item["formulas"]), ([], 1))
            self.assertEqual(list(folder.iterdir()), [path])
            self.assertEqual(path.read_bytes(), before)

    def test_shared_subtotal_requires_full_correct_column(self):
        shared = struct.pack("<BHH", 1, 6, 1)
        area = struct.pack("<BHHHHBBH", 0x2d, 65532, 65535, 0xc000, 0xc000, 0x19, 0x10, 0)
        tokens = {("shared", 0, 6, 1): (6, 4, area)}
        subtotal(shared, 3, 7, 4, tokens=tokens, sheet=0)
        for start, col in ((2, 4), (3, 6)):
            with self.assertRaises(AuditError):
                subtotal(shared, start, 7, col, tokens=tokens, sheet=0)

    def test_cross_references_follow_names_and_must_agree(self):
        pages = [{"index": 0, "role": "guide", "columns": {"opening": 2, "closing": 3, "name": 1}},
                 {"index": 1, "role": "detail"}]
        table = [["项目", "期初余额", "期末余额"], [], ["小计"]]
        grids = {0: [["其他业务成本"], ["主营业务成本"]], 1: table*2}
        links = {(0,r,c): (1,3*r,c) for r in (1,2) for c in (2,3)}
        formulas = set(links.values())
        def trace():
            return trace_components("营业成本", pages, grids, links, formulas)
        self.assertEqual([s["total"] for s in trace()], [6, 3])
        grids[0] = [["合成乙"], ["合成甲"]]
        custom = binding("自选项目", ["合成甲", "合成乙"])
        result = trace_components("自选项目", pages, grids, links, formulas, mapping=custom)
        self.assertEqual([s["total"] for s in result], [6, 3])
        grids[0] = [["其他业务成本"], ["主营业务成本"]]
        links[0,1,2] = (1,6,2)
        self.assertEqual(trace(), [])

    def test_reject_shifted_legacy_formula_and_short_sum(self):
        cols = dict(opening=2, debit=3, credit=4, closing=5)
        key = (0, 3, 5)
        def ref(col):
            return struct.pack("<BHH", 0x44, 2, col-1)
        expr = ref(2)+ref(3)+bytes([3])+ref(4)+bytes([4])
        rollforward({key: expr}, key, cols)
        with self.assertRaises(AuditError):
            rollforward({key: ref(1)+expr[5:]}, key, cols)
        span = struct.pack("<BHHHHBBH", 0x25, 2, 5, 3, 3, 0x42, 1, 4)
        subtotal(span, 3, 7, 4)
        with self.assertRaises(AuditError):
            subtotal(span, 3, 8, 4)

    def test_structural_roles_survive_column_and_row_permutations(self):
        for header in (["项目", "期初余额", "借方数", "贷方数", "期末余额"],
                       ["项目", "贷方数", "期初余额", "借方数", "期末余额"]):
            grid = [[], [], header, [None]*4+["调整前"], [], [], ["合计"]]
            item = detect_region("余额明细表", grid, {(5,5), (6,5)})
            self.assertEqual(item["start"], 5)
            self.assertEqual(item["columns"]["debit"], header.index("借方数")+1)
            self.assertEqual(item["inputs"], ["opening", "debit", "credit"])
            for title in ("合同检查明细表", "固定资产折旧测算表", "未知", "监盘明细表"):
                self.assertNotIn("inputs", detect_region(title, grid, set()))
            grid[4] = ["已有内容", 100]
            self.assertNotIn("inputs", detect_region("明细表", grid, set()))

    def test_guard_monthly_boundaries_and_manual_columns(self):
        rows = [["月份", "借方发生额", "贷方发生额", "审计调整"]]
        rows += [[f"{m}月", None, None, None] for m in range(1,13)] + [["合计"]]
        result = detect_region("分月发生额明细表", rows, set())
        self.assertEqual(result["count"], 12)
        self.assertEqual(result["inputs"], ["debit", "credit"])
        rows[3][0] = "2月"
        self.assertNotIn("inputs", detect_region("分月发生额明细表", rows, set()))

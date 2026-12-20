from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from openpyxl import load_workbook

from core.reconcile import Gate, console_lines
from core.v2.demo import setup, template
from core.v2.workflow import import_pack, run


class ReportTests(TestCase):
    def test_voucher_trace_truncation_and_original_file_positions(self):
        root = Path(self.enterContext(TemporaryDirectory())).resolve()
        paths, cfg = setup(root)
        paths["gl"].write_text("凭证号,日期,科目代码,借方金额,贷方金额\n" + "".join(
            f"S{i},2025/01/02,1002,1,0\n" for i in range(101)), encoding="utf8")
        (root / "skip.xls").write_bytes(b"unopened")
        template(root / "form.xlsx")
        payload = import_pack(root, ["skip.xls", "form.xlsx"], lambda *_: "ALL")
        with redirect_stdout(StringIO()) as stdout:
            dest, passed = run(root, paths, cfg, payload)
        self.assertFalse(passed)
        self.assertIn("异常总数 103，展示 100 条，已截断 3 条", stdout.getvalue())
        self.assertNotIn("S0", stdout.getvalue())
        book = load_workbook(dest / "勾稽与来源.xlsx")
        self.assertIn("2025-01-02 / S0", book["待复核事项"]["B2"].value)
        self.assertIn("已截断", book["待复核事项"]["C102"].value)
        self.assertEqual(book["勾稽结果"]["B4"].value, "未通过")
        self.assertEqual(book["模板验收"]["A2"].value, 1)
        self.assertEqual(book["模板验收"]["A3"].value, 2)
        self.assertIn("001_底稿.xlsx", book["模板验收"]["C3"].value)
        book.close()

    def test_warnings_do_not_displace_failures(self):
        gate = Gate("1. 勾稽", "合成")
        gate.add("位置", "告警", warning=True)
        for _ in range(101):
            gate.add("位置", "差异")
        self.assertEqual(len(gate.findings), 101)
        self.assertIn("展示 100 条，已截断 1 条", console_lines([gate], {}, None, show_amounts=False)[0])

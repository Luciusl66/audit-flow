from contextlib import closing, redirect_stdout, redirect_stderr
from io import BytesIO, StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

from core.excel_writer import finish_openpyxl
from core.schema import AuditError
from core.v2.cli import main, wizard
from core.v2.demo import setup, template
from core.v2.workflow import import_pack, run, unpack
from core.v2.boundary import read_json


class OutputTests(TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()
        self.paths, self.cfg = setup(self.root)
        self.blank = self.root / "sample.xlsx"
        template(self.blank)

    def pack(self, name="sample.xlsx"):
        return import_pack(self.root, [name], lambda *_: "ALL")

    def test_rerun_and_offline_values(self):
        original = self.blank.read_bytes()
        with patch("socket.socket", side_effect=AssertionError), patch("subprocess.run", side_effect=AssertionError):
            dest, ok = run(self.root, self.paths, self.cfg, self.pack())
            self.assertTrue(ok)
            again, ok = run(self.root, self.paths, read_json(dest / "输入.adapter.json"),
                            (dest / "模板.afpack").read_bytes())
            self.assertTrue(ok)
        self.assertNotEqual(again, dest)
        self.assertEqual(original, self.blank.read_bytes())
        out = again / "001_底稿.xlsx"
        book = load_workbook(out, data_only=True)
        self.assertEqual(book["导引表"]["A3"].value, "1002")
        self.assertEqual(book["导引表"]["G3"].value, 150)
        self.assertEqual(book["导引表"]["G4"].value, -150)
        self.assertEqual(book["导引表"]["G5"].value, 0)
        self.assertIsNone(book["合同检查表"]["A2"].value)
        self.assertIn("A1:H1", book["导引表"].merged_cells)
        book.close()
        book = load_workbook(out)
        self.assertEqual(book["导引表"]["G3"].value, "='余额明细表'!G3")
        book.close()

    def test_recursive_zip_reordered_and_unsupported(self):
        folder = self.root / "firm" / "v1"
        folder.mkdir(parents=True)
        book = Workbook()
        sheet = book.active
        sheet.title = "F1"
        sheet["A2"] = "科目明细表"
        sheet.append(["科目名称", "期末余额", "科目编号", "本期发生额"])
        sheet.merge_cells("D3:E3")
        sheet.append([None, None, None, "贷方", "借方"])
        for name in ("检查明细表", "未知表", "固定资产折旧测算表"):
            book.create_sheet(name).append(["科目编码", "期末余额"])
        book.save(folder / "form.xlsx")
        book.close()
        with ZipFile(self.root / "firm" / "more.zip", "w") as z:
            z.write(self.blank, "a/b.xlsx")
            z.writestr("other.xls", b"not opened")
        pack = self.pack("firm")
        books, skipped = unpack(pack)
        self.assertEqual(len(books), 2)
        self.assertEqual(len(skipped), 1)
        dest, passed = run(self.root, self.paths, self.cfg, pack)
        self.assertTrue(passed)
        out = load_workbook(dest / "002_底稿.xlsx")
        self.assertEqual([out["F1"][c].value for c in ("C5", "B5", "D5", "E5", "B6")],
                         ["1002", 150, 0, 50, -150])
        for s in out.worksheets[1:]:
            self.assertIsNone(s["A2"].value)
        out.close()

    def test_unsafe_or_wrong_formula_and_partial_publish(self):
        original = self.blank.read_bytes()
        for value in ("=WEBSERVICE(\"SECRET\")", "='余额明细表'!G4", "=G3", "occupied"):
            book = load_workbook(BytesIO(original))
            book["导引表"]["G3"] = value
            book.save(self.blank)
            book.close()
            with self.subTest(value=value), self.assertRaises(AuditError):
                run(self.root, self.paths, self.cfg, self.pack())
        self.blank.write_bytes(original)
        with patch("core.v2.workflow.report", side_effect=OSError), self.assertRaises(OSError):
            run(self.root, self.paths, self.cfg, self.pack())
        self.assertEqual(list(self.root.glob(".stage-*")), [])
        self.assertFalse(any(p.is_dir() for p in self.root.iterdir()))

    def test_tampered_pack_and_coverage(self):
        buf = BytesIO()
        with ZipFile(BytesIO(self.pack())) as z, ZipFile(buf, "w") as out:
            for name in z.namelist():
                out.writestr(name, z.read(name).replace(b'"start": 3', b'"start": 9'))
        with self.assertRaises(AuditError):
            unpack(buf.getvalue())
        path = self.paths["gl"]
        path.write_text(path.read_text().replace(",50,0", ",51,0"))
        dest, passed = run(self.root, self.paths, self.cfg, self.pack())
        self.assertFalse(passed)
        self.assertTrue(dest.name.startswith("待复核"))

    def test_reopened_workbook_rejects_changed_formula_or_manual_cell(self):
        pack = self.pack()
        for sheet, address, value, reason in (("导引表", "G3", 150, "公式发生变化"),
                                               ("合同检查表", "A1", "合成改写", "非目标单元格")):
            def tamper(*args):
                result = finish_openpyxl(*args)
                with closing(load_workbook(result)) as saved:
                    saved[sheet][address] = value
                    saved.save(result)
                return result

            with (self.subTest(sheet=sheet), patch("core.v2.templates.finish_openpyxl", side_effect=tamper),
                  self.assertRaisesRegex(AuditError, reason)):
                run(self.root, self.paths, self.cfg, pack)
            self.assertFalse(any(p.is_dir() for p in self.root.iterdir()))

    def test_gl_account_missing_from_balance_sheet_is_located_and_marked_for_review(self):
        gl = self.paths["gl"]
        gl.write_text(gl.read_text(encoding="utf8") + "02,2025/03/01,9001,0.01,0\n"
                      "02,2025/03/01,9002,0,0.01\n", encoding="utf8")
        dest, passed = run(self.root, self.paths, self.cfg, self.pack())
        self.assertFalse(passed)
        self.assertTrue(dest.name.startswith("待复核_"))
        with closing(load_workbook(dest / "勾稽与来源.xlsx")) as book:
            self.assertEqual(book["勾稽结果"]["B3"].value, "未通过")
            self.assertEqual([row[1] for row in book["待复核事项"].values if row[2] == "缺少对应余额表科目"],
                             ["GL 4", "GL 5"])

    def test_operator_and_admission(self):
        answers = ["tb.csv", "gl.csv", "prior.csv", "", "借贷分列", "2025", "元", "YYYY/MM/DD",
                   "否", "否", "是", "", "", "", "是", "", "sample.xlsx", "是", "ALL"]
        with patch("builtins.input", side_effect=answers), redirect_stdout(StringIO()):
            dest, ok = wizard(self.root)
        self.assertTrue(ok)
        self.assertTrue((dest / "模板.afpack").is_file())
        with patch("core.v2.cli.protected_root", side_effect=OSError("SECRET")), redirect_stderr(StringIO()) as err:
            self.assertEqual(main(["workspace"]), 2)
            self.assertNotIn("SECRET", err.getvalue())

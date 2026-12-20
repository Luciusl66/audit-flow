"""Public synthetic exports only. No external spreadsheets are needed."""
from contextlib import redirect_stdout
from copy import deepcopy
from io import StringIO
from pathlib import Path
from struct import pack, pack_into
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from openpyxl import load_workbook

from adapters.declarative import adapt, check_profile, propose, tables
from core.schema import AuditError
from core.v2.cli import preview, wizard
from core.v2.demo import setup, template
from core.v2.model import paper, preflight
from core.v2.workflow import import_pack, run


def binary_values(rows, extra=b""):
    """A single-sheet BIFF8 value export inside a minimal v3 OLE container."""
    def record(kind, payload=b""):
        return pack("<HH", kind, len(payload)) + payload

    def bof(kind):
        return record(0x809, pack("<4H2I", 0x600, kind, 0xdbb, 1996, 0x41, 6))

    eof = record(10)
    header = bof(5) + record(0x42, pack("<H", 1200))
    name = b"\0\0\1\0S"
    start = len(header) + 8 + len(name) + len(eof)
    stream = header + record(0x85, pack("<I", start) + name) + eof + bof(16)
    stream += record(0x200, pack("<IIHHH", 0, len(rows), 0, len(rows[0]), 0))
    for i, row in enumerate(rows):
        for j, text in enumerate(row):
            stream += record(0x204, pack("<HHHHB", i, j, 0, len(text), 1) + text.encode("utf-16le"))
    stream = (stream + extra + eof).ljust(4096, b"\0")
    end, free = 0xfffffffe, 0xffffffff
    header = bytearray(512)
    header[:8] = bytes.fromhex("D0CF11E0A1B11AE1")
    pack_into("<5H", header, 24, 62, 3, 0xfffe, 9, 6)
    pack_into("<9I", header, 40, 0, 1, 1, 0, 4096, end, 0, end, 0)
    pack_into("<109I", header, 76, 0, *([free]*108))
    fat = pack("<128I", 0xfffffffd, end, *range(3, 10), end, *([free]*118))
    directory = bytearray(512)
    for i, name in enumerate(("Root Entry", "Workbook")):
        offset = i*128
        encoded = (name + "\0").encode("utf-16le")
        directory[offset:offset+len(encoded)] = encoded
        pack_into("<HBBIII", directory, offset+64, len(encoded), 2 if i else 5, 1, free, free, free if i else 1)
        pack_into("<IQ", directory, offset+116, 2 if i else end, 4096 if i else 0)
    return bytes(header + fat + directory + stream)


class CleaningTest(TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(TemporaryDirectory())).resolve()
        self.paths, self.cfg = setup(self.root)
        self.cfg["version"] = 2
        template(self.root / "sample.xlsx")
        self.payload = import_pack(self.root, ["sample.xlsx"], lambda *_: "ALL")
        self.original = adapt(self.paths, self.cfg).data

    def override(self, key, value, rules, encoding="utf-8"):
        path = self.paths[key]
        path.write_text(value, encoding=encoding)
        self.cfg["tables"][key] = propose(path, key, clean=rules, encoding=encoding)

    def test_gb18030_voucher_join_fill_and_blank_first_line(self):
        text = ("日期,凭证字,凭证号,科目编码,借方金额,贷方金额\n"
                "2025/02/01,记,01,1002,50,0\n,,,4001,0,50\n")
        rules = {"join_voucher": {"word_col": 1, "num_col": 2, "sep": "-"}, "fill_down": ["date", "voucher_no"]}
        self.override("gl", text, rules, "gb18030")
        imported = adapt(self.paths, self.cfg)
        self.assertEqual([(r.voucher_no, r.date.month) for r in imported.data.gl], [("记-01", 2)]*2)
        for bad in (text.replace("2025/02/01", ""), text.replace("记,", ","), text.replace(",,,4001", "\n,,,4001")):
            self.paths["gl"].write_text(bad, encoding="gb18030")
            with self.assertRaises(AuditError):
                adapt(self.paths, self.cfg)

    def test_cleaning_options_cannot_take_money_or_unknown_fields(self):
        for rules in ({"fill_down": ["debit"]}, {"fill_down": ["account_code"]}, {"eval": "anything"},
                      {"aux_columns": {"cols": [3], "mode": "join", "sep": "-"}},
                      {"currency_filter": {"col": 4, "keep": ["CNY"]}}, {"skip_keywords": ["1002"]}):
            bad = deepcopy(self.cfg)
            bad["tables"]["gl"]["clean"] = rules
            with self.subTest(rules=rules), self.assertRaises(AuditError):
                check_profile(bad, self.paths)
        self.cfg["tables"]["tb"]["encoding"] = "anything"
        with self.assertRaises(AuditError):
            check_profile(self.cfg, self.paths)

    def test_biff8_clean_values_and_reject_formulas_errors_or_bad_container(self):
        rows = [line.split(",") for line in self.paths["tb"].read_text(encoding="utf8").splitlines()]
        file = self.paths["tb"] = self.root / "value.xls"
        file.write_bytes(binary_values(rows))
        self.cfg["tables"]["tb"] = propose(file, "tb")
        self.assertEqual(adapt(self.paths, self.cfg).data, self.original)
        for blob in (b"bad", binary_values(rows, pack("<HH", 6, 0)), binary_values(rows, pack("<HH", 0x205, 0)),
                     binary_values(rows, pack("<HH", 0xe5, 0)), binary_values(rows, pack("<HH", 0x2f, 0))):
            file.write_bytes(blob)
            with self.assertRaises(AuditError):
                tables(file)

    def test_code_name_level_and_direction(self):
        rules = {"code_name_split": {"col": 0, "mode": "bracket"},
                 "infer_level": {"mode": "lengths", "pattern": [4, 2]},
                 "infer_direction": {"mode": "confirmed_map", "by_root": {"1002": "借", "4001": "贷"}}}
        text = ("编码名称,期初借方,期初贷方,本期借方,本期贷方,期末借方,期末贷方\n"
                "[1002]银行存款,100,0,50,0,150,0\n[4001]实收资本,0,100,0,50,0,150\n")
        self.override("tb", text, rules)
        self.assertEqual(adapt(self.paths, self.cfg).data, self.original)
        for bad in ("1002", "[10021]", "[9999]"):
            self.paths["tb"].write_text(text.replace("[1002]", bad), encoding="utf8")
            with self.assertRaises(AuditError):
                adapt(self.paths, self.cfg)
        rules["infer_level"] = {"mode": "delimiter"}
        for separator, mode in ((" ", "space"), ("/", "slash")):
            rules["code_name_split"]["mode"] = mode
            self.override("tb", text.replace("[", "").replace("]", separator), rules)
            self.assertEqual(adapt(self.paths, self.cfg).data, self.original)

    def test_multiple_auxiliary_columns(self):
        rules = {"aux_columns": {"cols": [5, 6], "mode": "first_non_empty", "sep": " / "}}
        text = self.paths["gl"].read_text(encoding="utf8").splitlines()
        self.override("gl", text[0] + ",客户,供应商\n" + text[1] + ",甲,\n" + text[2] + ",,乙\n", rules)
        self.assertEqual([r.aux_name for r in adapt(self.paths, self.cfg).data.gl], ["甲", "乙"])
        self.paths["gl"].write_text(text[0] + ",客户,供应商\n" + text[1] + ",甲,乙\n", encoding="utf8")
        with self.assertRaises(AuditError):
            adapt(self.paths, self.cfg)
        rules["aux_columns"]["mode"] = "join"
        self.assertEqual(adapt(self.paths, self.cfg).data.gl[0].aux_name, "甲 / 乙")

    def test_excluded_rows_in_report_and_unchanged_controls(self):
        text = self.paths["tb"].read_text(encoding="utf8").splitlines()
        data = "\n".join([text[0]+",币种", text[1]+",综合本位币", text[1]+",USD", "本月合计", text[2]+",综合本位币"])
        rules = {"currency_filter": {"col": 10, "keep": ["综合本位币"]}, "skip_keywords": ["本月合计"]}
        self.override("tb", data, rules)
        imported = adapt(self.paths, self.cfg)
        self.assertEqual(imported.data, self.original)
        self.assertEqual(imported.controls["tb"][0], 2)
        out, passed = run(self.root, self.paths, self.cfg, self.payload)
        self.assertTrue(passed)
        book = load_workbook(out / "勾稽与来源.xlsx")
        refs = list(book["来源行列"].values)
        self.assertTrue(any(r[2] == 3 and "币种" in r[1] for r in refs))
        self.assertTrue(any(r[2] == 4 and "本月合计" in r[1] for r in refs))
        book.close()

    def auxiliary(self):
        paths = self.paths["aux_tb"] = [self.root / "a.csv", self.root / "b.csv"]
        header = self.paths["tb"].read_text(encoding="utf8").splitlines()[0] + ",辅助项目\n"
        paths[0].write_text(header + "1002,银行存款,1,借,60,0,50,0,110,0,甲\n", encoding="utf8")
        paths[1].write_text(header + "1002,银行存款,1,借,40,0,0,0,40,0,乙\n", encoding="utf8")
        self.cfg["tables"]["aux_tb"] = [propose(p, "aux_tb") for p in paths]
        for k in ("gl", "prior"):
            title, bank, contra = self.paths[k].read_text(encoding="utf8").splitlines()
            parts = [bank + ",甲"] if k == "gl" else ["1002,银行存款,60,0,甲", "1002,银行存款,40,0,乙", bank+","]
            self.override(k, "\n".join([title+",辅助项目", *parts, contra+","]), {})
        return paths

    def test_auxiliary_files_match_and_one_cent_difference_fails(self):
        _, other = self.auxiliary()
        imported = adapt(self.paths, self.cfg)
        ledger, gates = preflight(imported, True)
        self.assertTrue(all(g.status == "PASS" for g in gates))
        rows = list(paper(ledger, imported.lines, "detail", ["1002"]))
        self.assertEqual([r.source for r in rows], ["AUX_TB 2", "AUX_TB_2 2"])
        other.write_text(other.read_text(encoding="utf8").replace(",40,", ",40.01,"), encoding="utf8")
        _, gates = preflight(adapt(self.paths, self.cfg), True)
        self.assertEqual(gates[0].status, "PASS")
        self.assertEqual(gates[2].status, "FAILED")
        self.assertTrue(any("辅助汇总" in msg for _, msg, _, _ in gates[2].findings))

    def test_auxiliary_duplicates_and_unmatched_rejected(self):
        first, second = self.auxiliary()
        original = second.read_text(encoding="utf8")
        for bad in (first.read_text(encoding="utf8"), original.replace("1002", "9999"), original.replace("乙", "")):
            second.write_text(bad, encoding="utf8")
            with self.assertRaises(AuditError):
                adapt(self.paths, self.cfg)
        second.write_text(original, encoding="utf8")
        tb = self.paths["tb"].read_text(encoding="utf8").splitlines()
        self.override("tb", "\n".join([tb[0]+",辅助项目", tb[1]+",甲", tb[2]+","]), {})
        with self.assertRaises(AuditError):
            adapt(self.paths, self.cfg)

    def test_auxiliary_multiple_sources_publish_and_round_trip(self):
        from openpyxl import Workbook
        from core.v2.boundary import read_json

        self.auxiliary()
        book = Workbook()
        book.active.title = "余额明细表"
        book.active.append(["科目编码", "辅助项目", "期末余额", "来源行"])
        book.save(self.root / "detail.xlsx")
        book.close()
        pack = import_pack(self.root, ["detail.xlsx"], lambda *_: "ALL")
        dest, passed = run(self.root, self.paths, self.cfg, pack)
        self.assertTrue(passed)
        cfg = read_json(dest / "输入.adapter.json")
        out, passed = run(self.root, self.paths, cfg, (dest / "模板.afpack").read_bytes())
        self.assertTrue(passed)
        saved = load_workbook(out / "001_底稿.xlsx", data_only=True)
        self.assertEqual([r[1:] for r in list(saved.active.values)[1:3]],
                         [("甲", 110, "AUX_TB 2"), ("乙", 40, "AUX_TB_2 2")])
        saved.close()
        self.paths["aux_tb"][1].write_text(
            self.paths["aux_tb"][1].read_text(encoding="utf8").replace(",40,", ",40.01,"), encoding="utf8")
        review, passed = run(self.root, self.paths, cfg, pack)
        self.assertFalse(passed)
        self.assertTrue(review.name.startswith("待复核_"))

    def test_preview_pins_inputs_and_displays_no_voucher_details(self):
        with redirect_stdout(StringIO()) as screen:
            confirmed = preview(self.paths, self.cfg)
        self.assertIn("独立控制数", screen.getvalue())
        self.assertNotIn("2025/02/01", screen.getvalue())
        path = self.paths["gl"]
        path.write_text(path.read_text(encoding="utf8").replace("02/01", "02/02"), encoding="utf8")
        with self.assertRaisesRegex(AuditError, "预览后"):
            run(self.root, self.paths, self.cfg, self.payload, confirmed_digests=confirmed)

    def test_advanced_wizard_with_preset_and_preview(self):
        answers = ["tb.csv", "gl.csv", "prior.csv", "V2", "", "借贷分列", "2025", "元", "YYYY/MM/DD",
                   "否", "否", "是", "UTF-8", "", "是", "", "UTF-8", "", "", "UTF-8", "", "",
                   "是", "", "sample.xlsx", "是", "ALL"]
        with patch("builtins.input", side_effect=answers), redirect_stdout(StringIO()) as screen:
            _, passed = wizard(self.root)
        self.assertTrue(passed)
        self.assertIn("独立控制数", screen.getvalue())

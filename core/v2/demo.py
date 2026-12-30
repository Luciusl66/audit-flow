"""Synthetic inputs and a two-sheet numerical cross-reference, with a manual control sheet."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from adapters.declarative import adapt, propose
from core.accounts import Ledger
from core.v2.suite import SuitePlan, propose_suite
from core.v2.workflow import import_pack, run


def setup(folder):
    paths = {k: folder / (k + ".csv") for k in ("tb", "gl", "prior")}
    paths["tb"].write_text("科目编码,科目名称,级次,方向,期初借方,期初贷方,本期借方,本期贷方,期末借方,期末贷方\n"
                           "1002,银行存款,1,借,100,0,50,0,150,0\n4001,实收资本,1,贷,0,100,0,50,0,150\n", encoding="utf8")
    paths["gl"].write_text("凭证号,日期,科目代码,借方金额,贷方金额\n"
                           "01,2025/02/01,1002,50,0\n01,2025/02/01,4001,0,50\n", encoding="utf8")
    paths["prior"].write_text("科目编码,科目名称,上年审定借方,上年审定贷方\n"
                              "1002,银行存款,100,0\n4001,实收资本,0,100\n", encoding="utf8")
    config = dict(version=1, year=2025, unit="元", currency="CNY", layout="split", date="YYYY/MM/DD",
                  blank_zero=False, subtotals="reject", complete=True, confirmed=True,
                  tables={k: propose(p, k) for k, p in paths.items()})
    return paths, config


def template(target):
    book = Workbook()
    book.active.title = "导引表"
    book.create_sheet("余额明细表")
    for sheet in book:
        sheet.merge_cells("A1:H1")
        sheet["A1"] = f"合成演示   /   {sheet.title}    ·    借正贷负    ·    人民币元"
        sheet["A1"].font = Font(size=16, bold=True, color="174459")
        sheet.row_dimensions[1].height = 38
        sheet.append(["科目编码", "科目名称", "上年审定数", "期初余额", "本期借方", "本期贷方", "期末未审数", "来源行"])
        for c in sheet[2]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="135966")
            sheet.column_dimensions[c.column_letter].width = 19
        for row in sheet.iter_rows(min_row=3, max_row=5, min_col=3, max_col=7):
            for c in row:
                c.number_format = '#,##0.00;[Red](#,##0.00);0.00'
        sheet["A5"] = "合计"
        sheet["G5"] = "=SUM(G3:G4)"
        if sheet.title == "导引表":
            for i in (3, 4):
                sheet[f"G{i}"] = f"='余额明细表'!G{i}"
        sheet.freeze_panes = "C3"
    book.create_sheet("合同检查表")["A1"] = "人工执行，保留原页"
    book.save(target)
    book.close()


def demo(root):
    paths, cfg = setup(root)
    template(root / "示例.xlsx")
    pack = import_pack(root, ["示例.xlsx"], lambda *_: "ALL")
    return run(root, paths, cfg, pack)


def suite_data(folder):
    paths, cfg = setup(folder)
    with paths["tb"].open("a", encoding="utf8") as tb:
        tb.write("1122,应收账款,1,借,0,0,100,0,100,0\n"
                 "112201,合成往来甲,2,借,0,0,60.01,0,60.01,0\n"
                 "112202,合成往来乙,2,借,0,0,39.99,0,39.99,0\n"
                 "1601,固定资产,1,借,0,0,40,0,40,0\n"
                 "2202,应付账款,1,贷,0,0,0,40,0,40\n"
                 "2501,长期借款,1,贷,0,0,0,20,0,20\n"
                 "1001,库存现金,1,借,0,0,20,10,10,0\n"
                 "6001,主营业务收入,1,贷,0,0,0,100,0,100\n"
                 "6601,销售费用,1,借,0,0,10,0,10,0\n")
    with paths["gl"].open("a", encoding="utf8") as gl:
        gl.write("02,2025/03/01,112201,60.01,0\n02,2025/03/01,112202,39.99,0\n"
                 "02,2025/03/01,6001,0,100\n03,2025/04/01,1601,40,0\n03,2025/04/01,2202,0,40\n"
                 "04,2025/05/01,1001,20,0\n04,2025/05/01,2501,0,20\n"
                 "05,2025/06/01,6601,10,0\n05,2025/06/01,1001,0,10\n")
    return paths, cfg


def demo_suite(root):
    paths, cfg = suite_data(root)
    sample = adapt(paths, cfg)
    mapping = propose_suite(Ledger(sample.data), lambda *_: None)
    return run(root, paths, cfg, SuitePlan(mapping), confirmed_digests=sample.digests)

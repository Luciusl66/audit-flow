"""生成可重复的 2025 年制造业模拟账套并回读对账。依赖 openpyxl（见 requirements.txt）。"""

import argparse
from calendar import monthrange
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from math import ceil
from pathlib import Path
from tempfile import TemporaryDirectory
from unicodedata import east_asian_width

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties


YEAR = 2025
YEAR_END = date(YEAR, 12, 31)
FILENAME = "制造企业_审计测试账套_2025年度.xlsx"
CENT = Decimal("0.01")
ZERO = Decimal("0.00")
VAT = Decimal("0.13")
SURCHARGE = Decimal("0.12")
INCOME_TAX = Decimal("0.25")

# 期初和凭证按科目及往来编码存放。方向为科目通常余额方向。
CHART = {
    "1001": ("库存现金", "资产", "借"),
    "1002": ("银行存款", "资产", "借"),
    "1122": ("应收账款", "资产", "借"),
    "1123": ("预付账款", "资产", "借"),
    "1221": ("其他应收款", "资产", "借"),
    "1231": ("坏账准备", "资产", "贷"),
    "1403": ("原材料", "资产", "借"),
    "1405": ("库存商品", "资产", "借"),
    "1406": ("发出商品", "资产", "借"),
    "1407": ("周转材料", "资产", "借"),
    "1471": ("存货跌价准备", "资产", "贷"),
    "1601": ("固定资产", "资产", "借"),
    "1602": ("累计折旧", "资产", "贷"),
    "1701": ("无形资产", "资产", "借"),
    "1702": ("累计摊销", "资产", "贷"),
    "2202": ("应付账款", "负债", "贷"),
    "2204": ("合同负债", "负债", "贷"),
    "2211": ("应付职工薪酬", "负债", "贷"),
    "2221": ("应交税费", "负债", "贷"),
    "2241": ("其他应付款", "负债", "贷"),
    "4001": ("实收资本", "所有者权益", "贷"),
    "4101": ("盈余公积", "所有者权益", "贷"),
    "4103": ("本年利润", "所有者权益", "贷"),
    "4104": ("未分配利润", "所有者权益", "贷"),
    "5001": ("生产成本", "成本", "借"),
    "5101": ("制造费用", "成本", "借"),
    "6001": ("主营业务收入", "损益", "贷"),
    "6401": ("主营业务成本", "损益", "借"),
    "6403": ("税金及附加", "损益", "借"),
    "6601": ("销售费用", "损益", "借"),
    "6602": ("管理费用", "损益", "借"),
    "6603": ("财务费用", "损益", "借"),
    "6701": ("资产减值损失", "损益", "借"),
    "6702": ("信用减值损失", "损益", "借"),
    "6801": ("所得税费用", "损益", "借"),
}
AUX_CODES = {"1122", "1123", "1221", "1231", "2202", "2204", "2241"}
PNL = tuple(code for code, (_, category, _) in CHART.items() if category == "损益")
PARTIES = {
    "C001": ("样例澄铸工业传动有限公司", "客户"),
    "C002": ("样例临榫智能装备有限公司", "客户"),
    "C003": ("样例岭矩液压装备有限公司", "客户"),
    "C004": ("样例泊铂重型装备有限公司", "客户"),
    "C005": ("样例岚轴自动化有限公司", "客户"),
    "C006": ("样例棱泉精密传动有限公司", "客户"),
    "S001": ("样例津硅合金材料有限公司", "供应商"),
    "S002": ("样例越砧钢材有限公司", "供应商"),
    "S003": ("样例洛铣工业辅料有限公司", "供应商"),
    "S004": ("样例渝锻精密铸件有限公司", "供应商"),
    "S005": ("样例科镗数控设备有限公司", "供应商"),
    "O001": ("样例禾栈产业园运营有限公司", "其他"),
    "O002": ("样例云钳设备租赁有限公司", "其他"),
    "O003": ("样例栖驳工业物流有限公司", "其他"),
}

TB_SHEET = "科目余额表"
GL_SHEET = "科目序时账"
AUX_SHEET = "往来核算辅助明细表"
AUX_GL_SHEET = "往来核算逐笔明细"
MONTH_SHEET = "月度科目余额表"
AGING_SHEET = "应收款账龄与坏账准备"
COST_SHEET = "生产成本归集表"
NOTES_SHEET = "造数说明与审计点"
TB_MONEY = ("期初借方余额", "期初贷方余额", "本期借方发生额", "本期贷方发生额", "期末借方余额", "期末贷方余额")
AUX_MONEY = ("期初借方", "期初贷方", "本期借方发生额", "本期贷方发生额", "期末借方", "期末贷方")
TB_HEADER = ("科目编码", "科目名称", "科目类别", "方向", *TB_MONEY)
GL_HEADER = ("日期", "凭证字号", "摘要", "科目编码", "科目名称", "往来单位编码", "往来单位名称",
             "借方金额", "贷方金额", "核算项目/部门/存货标签", "分录行号", "业务阶段")
AUX_HEADER = ("往来单位编码", "往来单位名称", "往来类型", "科目编码", "科目名称", *AUX_MONEY)
AGING_HEADER = ("科目编码", "科目名称", "往来单位编码", "往来单位名称", "单据编号", "初始确认日", "账龄天数",
                "账龄区间", "计提方式", "期末应收原值", "计提比例", "期末坏账准备")
COST_HEADER = ("会计月份", "生产工单", "产品", "分配工时", "期初在产品", "直接材料", "直接人工",
               "分配制造费用", "完工入库成本", "期末在产品")


def money(value):
    return Decimal(str(value)).quantize(CENT, rounding=ROUND_HALF_UP)


def split_balance(amount):
    return (amount.copy_abs(), ZERO) if amount >= ZERO else (ZERO, -amount)


def assert_zero(delta, label):
    # 即使以 python -O 运行也必须报错。
    if delta != ZERO:
        raise AssertionError(f"{label}差额={delta:.2f}")
    assert delta == ZERO, label


@dataclass(frozen=True)
class Posting:
    code: str
    amount: Decimal
    party: str = ""


@dataclass(frozen=True)
class Voucher:
    when: date
    tag: str
    summary: str
    postings: tuple[Posting, ...]
    stage: str


@dataclass(frozen=True)
class Receivable:
    code: str
    party: str
    document: str
    origin: date
    opening: Decimal = ZERO
    individual_rate: Decimal | None = None


class Ledger:
    def __init__(self, opening):
        self.opening = opening
        self.balances = defaultdict(lambda: ZERO, opening)
        self.vouchers = []

    def balance(self, code, party=None):
        if party is not None:
            return self.balances[code, party]
        return sum((amount for (account, _), amount in self.balances.items() if account == code), ZERO)

    def post(self, when, tag, summary, *postings, stage="经营"):
        if len(postings) < 2 or not all(line.amount for line in postings):
            raise ValueError(f"{tag}：凭证需至少两条非零分录")
        assert_zero(sum(line.amount for line in postings), f"{when} {tag} 凭证")
        for line in postings:
            if (line.code not in CHART or bool(line.party) != (line.code in AUX_CODES)
                    or (line.party and line.party not in PARTIES)):
                raise ValueError(f"{tag}：科目或往来编码无效 {line}")
            self.balances[line.code, line.party] += line.amount
        self.vouchers.append(Voucher(when, tag, summary, postings, stage))

    def transfer(self, when, tag, summary, debit, credit, amount, *, debit_party="", credit_party="", stage="经营"):
        self.post(when, tag, summary, Posting(debit, money(amount), debit_party),
                  Posting(credit, -money(amount), credit_party), stage=stage)

    def journal(self):
        rows = []
        for number, voucher in enumerate(sorted(self.vouchers, key=lambda item: item.when), start=1):
            for line_no, line in enumerate(voucher.postings, start=1):
                rows.append((voucher.when, f"记-{YEAR}-{number:04d}", voucher.summary, line.code,
                             CHART[line.code][0], line.party, PARTIES[line.party][0] if line.party else "",
                             *split_balance(line.amount), voucher.tag, line_no, voucher.stage))
        return rows


def start_ledger():
    documents = [
        Receivable("1122", "C001", "AR-OPEN-01", date(2024, 12, 20), money(480000)),
        Receivable("1122", "C002", "AR-OPEN-02", date(2024, 11, 27), money(320000)),
        Receivable("1122", "C003", "AR-OPEN-03", date(2024, 8, 18), money(260000)),
        Receivable("1122", "C004", "AR-IND-04", date(2024, 1, 10), money(240000), Decimal("0.75")),
        Receivable("1122", "C005", "AR-WO-05", date(2023, 5, 15), money(90000), Decimal("1")),
        Receivable("1122", "C006", "AR-REV-06", date(2024, 10, 10), money(130000), Decimal("0.10")),
        Receivable("1221", "O001", "DEP-OPEN", date(2024, 6, 1), money(85000)),
    ]
    opening = {(code, ""): money(value) for code, value in {
        "1001": 20000, "1002": 12000000, "1403": 2300000, "1405": 2180000, "1407": 90000,
        "1471": -58000, "1601": 22800000, "1602": -5700000, "1701": 1200000, "1702": -280000,
        "2211": -465000, "2221": -218000, "4001": -25000000, "4101": -1800000, "5001": 360000,
    }.items()}
    opening.update({key: money(value) for key, value in {
        ("1123", "S002"): 120000, ("2202", "S001"): -970000, ("2202", "S002"): -440000,
        ("2202", "S003"): -330000, ("2241", "O003"): -68000,
        ("1231", "C001"): -4800, ("1231", "C002"): -6400, ("1231", "C003"): -26000,
        ("1231", "C004"): -96000, ("1231", "C005"): -90000, ("1231", "C006"): -26000,
        ("1231", "O001"): -1700,
    }.items()})
    opening.update({(item.code, item.party): item.opening for item in documents})
    # 本夹具仅以此倒算上年滚存权益。生成交易后不再补差。
    opening["4104", ""] = -sum(opening.values(), ZERO)
    return Ledger(opening), documents


def purchase(book, when, tag, code, supplier, net, summary):
    net = money(net)
    tax = money(net * VAT)
    book.post(when, tag, summary, Posting(code, net), Posting("2221", tax),
              Posting("2202", -net - tax, supplier))
    return net + tax


def sale(book, documents, when, tag, customer, net):
    net = money(net)
    tax = money(net * VAT)
    book.post(when, tag, "客户取得控制权，确认赊销收入", Posting("1122", net + tax, customer),
              Posting("6001", -net), Posting("2221", -tax))
    documents.append(Receivable("1122", customer, tag, when))
    return net + tax


def receive(book, when, item, amount, summary="收到销售货款"):
    book.transfer(when, item.document, summary, "1002", item.code, amount, credit_party=item.party)


def production(book, month):
    """记录两条在正常产能下运行的产线，按实际机器工时分配当月费用。"""
    day = lambda number: date(YEAR, month, number)
    pool = f"MOH-{month:02d}"
    power = money(115200 + month * 2301 + Decimal("0.31"))
    equipment_dep = money(190000 + (12500 if month >= 6 else 0))
    indirect_labor = money(108000 + month * 700)
    supplies = money(13600 + month * 340)
    book.post(day(14), pool, "分摊车间电费及可抵扣进项税", Posting("5101", power),
              Posting("2221", money(power * VAT)), Posting("1002", -power - money(power * VAT)))
    book.post(day(18), pool, "计提车间和管理部门固定资产折旧", Posting("5101", equipment_dep),
              Posting("6602", money(25000)), Posting("1602", -equipment_dep - money(25000)))
    book.transfer(day(18), pool, "计提车间间接人工", "5101", "2211", indirect_labor)
    book.transfer(day(18), pool, "车间领用低值易耗品并一次摊销", "5101", "1407", supplies)
    overhead = power + equipment_dep + indirect_labor + supplies
    hours_a, hours_b = 1680 + month * 14, 1200 + month * 9
    overhead_a = money(overhead * hours_a / (hours_a + hours_b))
    jobs = (
        ("A", "精密传动轴", hours_a, money(960000 + month * 8200 + Decimal("0.57")),
         money(275000 + month * 2730), overhead_a, money(360000 if month == 1 else 0)),
        ("B", "液压阀体", hours_b, money(690000 + month * 6300 + Decimal("0.24")),
         money(186000 + month * 1640), overhead - overhead_a, ZERO),
    )
    result = []
    for sku, product, hours, material, labor, allocation, opening in jobs:
        job = f"MO-{month:02d}-{sku}"
        book.transfer(day(10), job, "工单领用直接材料", "5001", "1403", material)
        book.transfer(day(17), job, "归集工单直接人工", "5001", "2211", labor)
        book.transfer(day(20), job, "按机器工时分配制造费用", "5001", "5101", allocation)
        completed = opening + material + labor + allocation
        book.transfer(day(21), job, "工单完工并结转入库", "1405", "5001", completed)
        result.append((day(1), job, product, hours, opening, material, labor, allocation, completed, ZERO))
    return result


def operating_month(book, documents, month, previous_sales):
    day = lambda number: date(YEAR, month, number)
    expense = f"OPEX-{month:02d}"
    for code, summary in (("2221", "缴清上期税费"), ("2211", "发放上期工资及缴纳相关薪酬")):
        book.transfer(day(2), expense, summary, code, "1002", -book.balance(code))

    for item, gross in previous_sales:
        receive(book, day(8), item, money(gross * Decimal("0.92")))
    if month == 1:
        for item in documents[:3]:
            fraction = Decimal("0.60") if item.party == "C003" else Decimal("1")
            receive(book, day(8), item, money(item.opening * fraction), "收回部分上年赊销款")
        for vendor in ("S001", "S002", "S003"):
            book.transfer(day(9), "AP-OPEN", "支付上年采购款", "2202", "1002",
                          -book.balance("2202", vendor), debit_party=vendor)
        book.transfer(day(9), "LOG-OPEN", "结清上年物流费用", "2241", "1002", 68000, debit_party="O003")

    supplier = ("S001", "S002", "S003")[(month - 1) % 3]
    buy_tag = f"PO-{month:02d}"
    raw_net = money(1850000 + month * 16500 + Decimal("0.79"))
    payable = purchase(book, day(4), buy_tag, "1403", supplier, raw_net, "原材料验收并取得采购专票")
    consumables = purchase(book, day(6), buy_tag, "1407", "S003", 21300 + month * 280, "购入低值易耗品")
    book.transfer(day(26), buy_tag, "支付本批低值易耗品采购款", "2202", "1002", consumables, debit_party="S003")
    if month == 2:
        book.transfer(day(7), buy_tag, "用上年预付货款抵减本批采购应付款", "2202", "1123", 120000,
                      debit_party=supplier, credit_party=supplier)
        payable -= money(120000)
    book.transfer(day(26), buy_tag, "支付本批原材料采购首期款", "2202", "1002",
                  money(payable * Decimal("0.88")), debit_party=supplier)

    book.transfer(day(16), expense, "计提并摊销管理软件成本", "6602", "1702", 20000)
    book.transfer(day(17), expense, "计提销售人员薪酬", "6601", "2211", 31500 + month * 521)
    book.transfer(day(17), expense, "计提行政人员薪酬", "6602", "2211", 57900 + month * 414)
    book.transfer(day(24), expense, "计提第三方销售物流费用", "6601", "2241", 46730 + month * 253, credit_party="O003")
    if month > 1:
        book.transfer(day(25), expense, "支付上月物流费用", "2241", "1002", 46730 + (month - 1) * 253,
                      debit_party="O003")
    book.transfer(day(26), expense, "支付银行结算手续费", "6603", "1002", money(2250 + month * 33 + Decimal("0.07")))
    book.transfer(day(27), expense, "以备用金支付零星办公费用", "6602", "1001", 600 + month * 7)
    jobs = production(book, month)
    next_collections = []
    for index, (_, _, _, _, _, _, _, _, completed, _) in enumerate(jobs):
        customer = ("C001", "C002", "C003")[(month - 1 + index) % 3]
        tag = f"AR-{month:02d}-{index + 1}"
        net = (2650000 if index == 0 else 1800000) + 23041 * month + Decimal("0.63")
        gross = sale(book, documents, day(23 + index), tag, customer, net)
        cost = money(completed * (Decimal("0.89") if index == 0 else Decimal("0.91")))
        book.transfer(day(23 + index), tag, "客户验收并结转本批产品销售成本", "6401", "1405", cost)
        if month == 4 and index == 0:
            book.transfer(day(23), tag, "以预收货款冲抵本次销售应收款", "2204", "1122", 240000,
                          debit_party=customer, credit_party=customer)
            gross -= money(240000)
        next_collections.append((documents[-1], gross))
    return jobs, next_collections


OLD_FG_COST = money(160000)
OLD_FG_OPEN_RESERVE = money(40000)
OLD_FG_NRV = money(106000)
RM_COST, RM_NRV, RM_OPEN_RESERVE = map(money, (180000, "145123.19", 18000))
FG_COST, FG_NRV = map(money, (350000, "317140.50"))
CUTOFF_SHIPPED_COST = money("330250.19")
CUTOFF_PURCHASE = money("355410.57")
CUTOFF_ACCEPTED_REVENUE = money("799800.23")


def audit_cases(book, documents, month):
    day = lambda number: date(YEAR, month, number)
    if month == 3:
        receive(book, day(15), documents[6], 15000, "产业园租赁押金部分退回")
        book.transfer(day(19), "ADV-C001", "合同生效后收到客户预付款", "1002", "2204", 240000, credit_party="C001")
    if month == 5:
        receive(book, day(13), documents[5], 100000, "客户信用改善并支付部分欠款")
        lease_deposit = "DEP-EQUIP"
        book.transfer(day(15), lease_deposit, "支付设备租赁押金", "1221", "1002", 240000, debit_party="O002")
        documents.append(Receivable("1221", "O002", lease_deposit, day(15)))
        gross = purchase(book, day(18), "FA-LATHE", "1601", "S005", 1500000, "数控加工中心验收并达到预定可使用状态")
        book.transfer(day(20), "FA-LATHE", "支付设备价税合计的六成", "2202", "1002", money(gross * Decimal("0.60")),
                      debit_party="S005")
    if month == 6:
        book.transfer(day(10), "FA-LATHE", "付清设备购置尾款", "2202", "1002", -book.balance("2202", "S005"),
                      debit_party="S005")
        book.transfer(day(18), "INV-OLD", "按可变现净值补提旧批库存商品跌价准备", "6701", "1471",
                      OLD_FG_COST - OLD_FG_NRV - OLD_FG_OPEN_RESERVE)
        book.transfer(day(28), "INV-OLD", "旧批产品发出，等待客户实质验收", "1406", "1405", OLD_FG_COST)
    if month == 7:
        sale(book, documents, day(7), "INV-OLD", "C002", 108000)
        book.post(day(7), "INV-OLD", "验收后结转发出商品并转销对应跌价准备",
                  Posting("6401", OLD_FG_NRV), Posting("1471", OLD_FG_COST - OLD_FG_NRV), Posting("1406", -OLD_FG_COST))
        book.transfer(day(7), "INV-OLD", "支付旧批产品出售相关费用", "6601", "1002", 2000)
        receive(book, day(21), documents[-1], money(108000 * (1 + VAT)))
    if month == 8:
        book.transfer(day(18), "AR-WO-05", "已全额计提的应收款经批准核销", "1231", "1122", 90000,
                      debit_party="C005", credit_party="C005")
    if month == 11:
        book.transfer(day(19), "ADV-S004", "向铸件供应商支付预付货款", "1123", "1002", 190000, debit_party="S004")
    if month == 12:
        book.transfer(day(28), "ADV-C002", "收取下一年度订单预付款", "1002", "2204", 330000, credit_party="C002")
        book.transfer(day(29), "CUT-S01", "发货，合同约定客户实质验收后转移控制权", "1406", "1405", CUTOFF_SHIPPED_COST)
        book.transfer(day(30), "CUT-P01", "已验收入库暂估应付款，专票次年取得", "1403", "2202", CUTOFF_PURCHASE,
                      credit_party="S004")
        sale(book, documents, day(31), "CUT-S02", "C003", CUTOFF_ACCEPTED_REVENUE)
        book.transfer(day(31), "CUT-S02", "客户实质验收并结转销售成本", "6401", "1405", "450382.47")
        book.transfer(day(31), "INV-RM", "补提滞销原材料存货跌价准备", "6701", "1471", RM_COST - RM_NRV - RM_OPEN_RESERVE)
        book.transfer(day(31), "INV-FG", "计提慢动库存商品跌价准备", "6701", "1471", FG_COST - FG_NRV)
        book.transfer(day(31), "MO-12-WIP", "次年工单提前领料，期末留存在产品", "5001", "1403", "382000.43")


def aging_and_provision(book, documents):
    movements = defaultdict(lambda: ZERO)
    for voucher in book.vouchers:
        for line in voucher.postings:
            if line.code in {"1122", "1221"}:
                movements[line.code, line.party, voucher.tag] += line.amount

    aging_rows = []
    targets = defaultdict(lambda: ZERO)
    for item in documents:
        outstanding = item.opening + movements[item.code, item.party, item.document]
        if outstanding < ZERO:
            raise AssertionError(f"{item.document} 应收单据出现超收")
        if not outstanding:
            continue
        days, bucket, method, rate = aging_policy(item.code, item.origin, item.individual_rate)
        target = money(outstanding * rate)
        targets[item.party] += target
        aging_rows.append((item.code, CHART[item.code][0], item.party, PARTIES[item.party][0],
                           item.document, item.origin, days, bucket, method, outstanding, rate, target))

    parties = sorted({item.party for item in documents})
    for party in parties:
        delta = targets[party] + book.balance("1231", party)
        if delta:
            summary = "按年末预期信用损失补提坏账准备" if delta > ZERO else "按年末预期信用损失转回坏账准备"
            book.post(YEAR_END, f"ECL-{party}", summary, Posting("6702", delta), Posting("1231", -delta, party))
    return sorted(aging_rows, key=lambda row: (row[0], row[2], row[5], row[4]))


def aging_policy(code, origin, individual_rate):
    days = (YEAR_END - origin).days
    bucket, rate = next((bucket, Decimal(rate)) for ceiling, bucket, rate in (
        (90, "0–90天", "0.01"), (180, "91–180天", "0.03"),
        (365, "181–365天", "0.10"), (float("inf"), "366天及以上", "0.25"),
    ) if days <= ceiling)
    if individual_rate is not None:
        return days, bucket, "个别认定", individual_rate
    if code == "1221":
        return days, bucket, "押金组合", Decimal("0.02")
    return days, bucket, "账龄组合", rate


def close_month(book, month, tax_base_ytd, tax_ytd):
    closing_day = date(YEAR, month, monthrange(YEAR, month)[1])
    tag = f"CLOSE-{month:02d}"
    surcharge = money(max(-book.balance("2221"), ZERO) * SURCHARGE)
    if surcharge:
        book.transfer(closing_day, f"TAX-{month:02d}", "计提增值税相关附加", "6403", "2221", surcharge)
    tax_base_ytd -= sum((book.balance(code) for code in PNL), ZERO)
    tax_to_date = money(max(tax_base_ytd, ZERO) * INCOME_TAX)
    tax = tax_to_date - tax_ytd
    if tax:
        book.post(closing_day, f"TAX-{month:02d}", "按模拟税会一致口径计提当期所得税",
                  Posting("6801", tax), Posting("2221", -tax))
    pnl_lines = tuple(Posting(code, -book.balance(code)) for code in PNL if book.balance(code))
    net = sum((line.amount for line in pnl_lines), ZERO)
    if net:
        pnl_lines += (Posting("4103", -net),)
    book.post(closing_day, tag, "月末损益结转本年利润", *pnl_lines, stage="损益结转")
    if month == 12:
        profit = book.balance("4103")
        book.post(closing_day, "CLOSE-YEAR", "年度净损益结转未分配利润", Posting("4103", -profit),
                  Posting("4104", profit), stage="年度结转")
    return tax_base_ytd, tax_to_date


def journal_totals(rows, key):
    totals = defaultdict(lambda: [ZERO, ZERO])
    for row in rows:
        sides = totals[key(row)]
        sides[0] += row[7]
        sides[1] += row[8]
    return totals


def balance_columns(opening, movements):
    debit, credit = movements
    return (*split_balance(opening), debit, credit, *split_balance(opening + debit - credit))


def build_balances(opening, journal):
    opening_by_code = defaultdict(lambda: ZERO)
    for (code, _), amount in opening.items():
        opening_by_code[code] += amount
    movements = journal_totals(journal, lambda row: row[3])
    annual = [(code, *details, *balance_columns(opening_by_code[code], movements[code]))
              for code, details in CHART.items()]
    auxiliary_movements = journal_totals((row for row in journal if row[5]), lambda row: (row[3], row[5]))
    auxiliary_keys = {key for key in opening if key[0] in AUX_CODES} | auxiliary_movements.keys()
    auxiliary = [(party, *PARTIES[party], code, CHART[code][0],
                  *balance_columns(opening.get((code, party), ZERO), auxiliary_movements[code, party]))
                 for code, party in sorted(auxiliary_keys)]

    movements_by_month = journal_totals(journal, lambda row: (row[0].month, row[3]))
    monthly = []
    for month in range(1, 13):
        for code, details in CHART.items():
            values = balance_columns(opening_by_code[code], movements_by_month[month, code])
            monthly.append((date(YEAR, month, 1), code, *details, *values))
            opening_by_code[code] = values[-2] - values[-1]
    return annual, auxiliary, monthly


def audit_notes(journal):
    refs = defaultdict(dict)
    for row in journal:
        refs[row[9]][row[1]] = None
    cases = (
        ("账套口径", "", "虚构中型制造企业样例澄榫精密制造有限公司，为增值税一般纳税人，执行企业会计准则。会计期间为2025年1至12月，以人民币（CNY）元记账。",
         "金额为纯数值。正向借贷分列。往来表以科目编码加往来单位编码为主键。科目余额表的方向是科目通常方向。"),
        ("模拟税务假设", "", "假设货物及可抵扣电费税率为13%，附加按净增值税的12%模拟，所得税按累计正利润的25%模拟。",
         "假设模拟税会口径一致，使用应交税费总账核算。收到合同预付款时账列合同负债，交付时按交易全额计销项。"),
        ("销售跨期／发货在前", "CUT-S01", "2025-12-29发货，合同约定实质验收前的控制权仍由卖方保留，2026-01-05客户验收。",
         f"2025年仅从库存商品转入发出商品 {CUTOFF_SHIPPED_COST:,.2f} 元。对应收入和销售成本归入2026年。"),
        ("销售跨期／验收在前", "CUT-S02", "2025-12-31客户实质验收并取得控制权。当日合同付款请求权成立，2026-01-06开票。",
         f"2025年确认收入 {CUTOFF_ACCEPTED_REVENUE:,.2f} 元并结转成本 450,382.47 元。期末应收按价税合计勾稽。"),
        ("采购跨期／暂估入库", "CUT-P01", "2025-12-30原材料已验收，2026-01-07取得专票。",
         f"2025年暂估原材料和应付账款各 {CUTOFF_PURCHASE:,.2f} 元。2026年冲回暂估并按专票入账。"),
        ("坏账准备／个别认定", "ECL-C004", "C004期初应收240,000.00元，期初准备96,000.00元，年末个别认定计提比例75%。",
         "期末准备180,000.00元，补提84,000.00元。仅将该笔纳入个别认定。"),
        ("坏账准备／核销", "AR-WO-05", "C005期初应收已全额计提坏账准备，8月经批准核销。",
         "核销同时减少应收原值和坏账准备各90,000.00元。两项期末余额均为零。"),
        ("坏账准备／转回", "AR-REV-06,ECL-C006", "C006已回款100,000.00元，剩余30,000.00元按个别认定10%计提。",
         "期初准备26,000.00元，期末准备3,000.00元，当期转回23,000.00元。"),
        ("账龄组合与押金", "AR-OPEN-03,ECL-C003,ECL-O001,ECL-O002",
         "账龄以初始确认日计算。账龄组合采用1%、3%、10%、25%。押金组合采用2%。逐笔金额按分四舍五入。",
         "应收款账龄表原值按科目和往来编码对回应收账款、其他应收款，准备按往来编码对回坏账准备。"),
        ("跌价准备／发出后结转", "INV-OLD", f"旧批产品成本 {OLD_FG_COST:,.2f} 元，期初准备 {OLD_FG_OPEN_RESERVE:,.2f} 元，6月可变现净值 {OLD_FG_NRV:,.2f} 元。",
         f"6月补提 {OLD_FG_COST - OLD_FG_NRV - OLD_FG_OPEN_RESERVE:,.2f} 元并发出。7月验收时转销准备 {OLD_FG_COST - OLD_FG_NRV:,.2f} 元，结转净成本 {OLD_FG_NRV:,.2f} 元。"),
        ("跌价准备／期末计提", "INV-RM,INV-FG",
         f"原材料批次成本 {RM_COST:,.2f} 元，可变现净值 {RM_NRV:,.2f} 元。库存商品批次成本 {FG_COST:,.2f} 元，可变现净值 {FG_NRV:,.2f} 元。",
         f"原材料期初准备 {RM_OPEN_RESERVE:,.2f} 元，本期补提 {RM_COST - RM_NRV - RM_OPEN_RESERVE:,.2f} 元。库存商品本期计提 {FG_COST - FG_NRV:,.2f} 元。"),
        ("生产成本／工时分配", "MO-01-A,MO-01-B,MOH-01,MO-12-WIP",
         "含1月期初在产品，以及12月领料后跨年留存的在产品。每月的制造费用按两条产线机器工时分配，最后一条承担分尾差。",
         "按工单号追踪直接材料、直接人工、制造费用和完工入库。生产成本归集表可对回5001和5101。"),
        ("期间与损益结转", "CLOSE-12,CLOSE-YEAR", "每月末损益结转本年利润，12月末将年度净利润结转未分配利润。",
         "分析经营发生额时筛选业务阶段为经营。月度科目余额表各月期初衔接上月期末，年度表含全部结转凭证。"),
    )
    notes = []
    for case, tags, scenario, expectation in cases:
        tags_for_case = tags.split(",") if tags else []
        numbers = sorted({voucher for tag in tags_for_case for voucher in refs[tag]})
        references = "\n".join("，".join(numbers[index:index + 2]) for index in range(0, len(numbers), 2))
        notes.append((case, "\n".join(tags_for_case), references, scenario, expectation))
    return notes


def build_fixture():
    book, documents = start_ledger()
    tax_base_ytd = tax_ytd = ZERO
    sales = []
    cost_rows = []
    for month in range(1, 13):
        jobs, sales = operating_month(book, documents, month, sales)
        cost_rows.extend(jobs)
        audit_cases(book, documents, month)
        if month == 12:
            aging_rows = aging_and_provision(book, documents)
        tax_base_ytd, tax_ytd = close_month(book, month, tax_base_ytd, tax_ytd)
    wip = book.balance("5001")
    cost_rows.append((date(YEAR, 12, 1), "MO-12-WIP", "精密传动轴", 0, ZERO, wip, ZERO, ZERO, ZERO, wip))
    journal = book.journal()
    annual, auxiliary, monthly = build_balances(book.opening, journal)
    return {
        TB_SHEET: annual,
        GL_SHEET: journal,
        AUX_SHEET: auxiliary,
        AUX_GL_SHEET: [row for row in journal if row[5]],
        MONTH_SHEET: monthly,
        AGING_SHEET: aging_rows,
        COST_SHEET: cost_rows,
        NOTES_SHEET: audit_notes(journal),
    }


@dataclass(frozen=True)
class SheetSpec:
    headers: tuple[str, ...]
    widths: tuple[int, ...]
    money_start: int = 0
    money_stop: int = 0
    date_columns: tuple[int, ...] = ()
    percent_column: int = 0
    wraps: tuple[int, ...] = ()


TB_WIDTHS = (15, 21, 14, 10, 17, 17, 19, 19, 17, 17)
GL_WIDTHS = (15, 20, 49, 13, 21, 18, 33, 16, 16, 30, 12, 14)
SHEETS = {
    TB_SHEET: SheetSpec(TB_HEADER, TB_WIDTHS, 5, 10),
    GL_SHEET: SheetSpec(GL_HEADER, GL_WIDTHS, 8, 9, (1,)),
    AUX_SHEET: SheetSpec(AUX_HEADER, (17, 33, 13, 14, 18, 15, 15, 19, 19, 15, 15), 6, 11),
    AUX_GL_SHEET: SheetSpec(GL_HEADER, GL_WIDTHS, 8, 9, (1,)),
    MONTH_SHEET: SheetSpec(("会计月份", *TB_HEADER), (14, *TB_WIDTHS), 6, 11, (1,)),
    AGING_SHEET: SheetSpec(AGING_HEADER, (14, 17, 18, 33, 18, 16, 13, 17, 15, 18, 14, 18), 10, 12, (6,), 11),
    COST_SHEET: SheetSpec(COST_HEADER, (14, 16, 19, 15, 16, 16, 16, 17, 18, 16), 5, 10, (1,)),
    NOTES_SHEET: SheetSpec(("审计点", "核算标签", "2025年凭证字号", "模拟业务与假设", "预期用于验证的结果"),
                           (28, 26, 31, 64, 66), wraps=(2, 3, 4, 5)),
}


def wrapped_lines(value, width):
    def display_width(line):
        return sum(2 if east_asian_width(char) in {"W", "F"} else 1 for char in line)

    return sum(max(1, ceil(display_width(line) / (width - 3))) for line in str(value).split("\n"))


def write_workbook(path, tables, specs):
    book = Workbook()
    book.remove(book.active)
    book.calculation = CalcProperties(calcMode="autoNoTable", iterate=True, iterateCount=100, iterateDelta=0.001)
    header_font = Font(name="Microsoft YaHei", size=10, bold=True, color="24384A")
    body_font = Font(name="Microsoft YaHei", size=10, color="24384A")
    header_fill = PatternFill("solid", fgColor="E8EFF6")
    for name, spec in specs.items():
        sheet = book.create_sheet(name)
        sheet.append(spec.headers)
        for row in tables[name]:
            sheet.append(row)
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        sheet.sheet_view.showGridLines = False
        sheet.sheet_format.defaultRowHeight = 15
        sheet.row_dimensions[1].height = 23
        for column, width in enumerate(spec.widths, start=1):
            sheet.column_dimensions[get_column_letter(column)].width = width
        for cell in sheet[1]:
            cell.font, cell.fill = header_font, header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for cells in sheet.iter_rows(min_row=2):
            if spec.wraps:
                lines = max(wrapped_lines(cells[column - 1].value, spec.widths[column - 1]) for column in spec.wraps)
                sheet.row_dimensions[cells[0].row].height = max(30, 16 * lines + 5)
            for cell in cells:
                cell.font = body_font
                column = cell.column
                number = spec.money_start <= column <= spec.money_stop
                cell.alignment = Alignment(horizontal="right" if number else "left", vertical="center",
                                           wrap_text=column in spec.wraps)
                if column == spec.percent_column:
                    cell.number_format = "0.00%"
                elif column in spec.date_columns:
                    cell.number_format = "yyyy-mm" if name in {MONTH_SHEET, COST_SHEET} else "yyyy-mm-dd"
                elif number:
                    cell.number_format = "#,##0.00"
                elif isinstance(cell.value, str):
                    cell.number_format = "@"
    try:
        book.save(path)
    finally:
        book.close()


def read_fixture(path):
    book = load_workbook(path, data_only=False)
    try:
        if book.sheetnames != list(SHEETS):
            raise ValueError("工作表名称或顺序与夹具契约不符")
        tables = {}
        for name, spec in SHEETS.items():
            tab = book[name]
            rows = tab.iter_rows()
            if tab.merged_cells or tuple(cell.value for cell in next(rows)) != spec.headers:
                raise ValueError(f"{name}：出现合并单元格或表头不符")
            tables[name] = []
            for cells in rows:
                row = []
                for cell in cells:
                    value, column = cell.value, cell.column
                    key = f"{name}!{cell.coordinate}"
                    if cell.data_type in {"f", "e"}:
                        raise ValueError(f"{key}：要求纯值，无公式及错误")
                    if column in spec.date_columns:
                        if not isinstance(value, datetime) or value.time() != datetime.min.time():
                            raise ValueError(f"{key}：要求 Excel 日期")
                        value = value.date()
                    elif spec.money_start <= column <= spec.money_stop:
                        if type(value) not in {int, float} or Decimal(str(value)) != money(value):
                            raise ValueError(f"{key}：要求精确到分的数值")
                        value = money(value)
                    row.append("" if value is None else value)
                tables[name].append(tuple(row))
        return tables
    finally:
        book.close()


def indexed(rows, key, label):
    index = {key(row): row for row in rows}
    if len(index) != len(rows):
        raise ValueError(f"{label}：出现重复主键")
    return index


def check_group(label, comparisons):
    count = 0
    differences = []
    for key, actual, expected in comparisons:
        count += 1
        delta = actual - expected
        if delta:
            differences.append((key, delta))
    if not count:
        raise ValueError(f"{label}：缺少可比记录")
    largest = max((abs(delta) for _, delta in differences), default=ZERO)
    print(f"{label}（{count} 项）最大绝对差额={largest:.2f}")
    for key, delta in differences[:10]:
        print(f"  {key} 差额={delta:.2f}")
    assert_zero(largest, label)


def compare_columns(key, actual, expected, headers):
    return ((f"{key} {header}", left, right) for header, left, right in zip(headers, actual, expected, strict=True))


def verify_core(tables):
    journal = tables[GL_SHEET]
    annual = indexed(tables[TB_SHEET], lambda row: row[0], TB_SHEET)
    auxiliary = indexed(tables[AUX_SHEET], lambda row: (row[3], row[0]), AUX_SHEET)
    opening = start_ledger()[0].opening
    if annual.keys() != CHART.keys():
        raise ValueError("科目余额表：总账科目范围不符")
    vouchers = defaultdict(list)
    for row in journal:
        when, voucher, summary, code, name, party, party_name, debit, credit, tag, _, stage = row
        if (when.year != YEAR or not all((voucher, summary, tag, stage)) or code not in CHART or name != CHART[code][0]
                or bool(party) != (code in AUX_CODES) or (party and PARTIES.get(party, (None,))[0] != party_name)
                or (not party and party_name) or min(debit, credit) < ZERO or bool(debit) == bool(credit)):
            raise ValueError(f"序时账：日期、科目、往来映射或单侧借贷不合法 {voucher} {code}")
        vouchers[voucher].append(row)
    if {row[0].month for row in journal} != set(range(1, 13)):
        raise ValueError("序时账：必须覆盖12个月")
    if any(left[0] > right[0] for left, right in zip(journal, journal[1:])):
        raise ValueError("序时账：日期顺序不正确")
    for voucher, rows in vouchers.items():
        if len(rows) < 2 or len({(row[0], row[2], row[9], row[11]) for row in rows}) != 1:
            raise ValueError(f"{voucher}：同一凭证的日期、摘要、标签或业务阶段不一致")
        if [row[10] for row in rows] != list(range(1, len(rows) + 1)):
            raise ValueError(f"{voucher}：分录行号不连续")
    voucher_totals = journal_totals(journal, lambda row: row[1])
    check_group("01 逐张凭证借贷平衡", ((key, dr, cr) for key, (dr, cr) in voucher_totals.items()))

    movements = journal_totals(journal, lambda row: row[3])
    check_group("02 序时账对科目余额表本期发生额", (
        check for code, row in annual.items()
        for check in compare_columns(code, row[6:8], movements[code], TB_MONEY[2:4])
    ))
    opening_totals = defaultdict(lambda: ZERO)
    for (code, _), amount in opening.items():
        opening_totals[code] += amount
    for code, row in annual.items():
        if row[1:4] != CHART[code] or min(row[4:]) < ZERO:
            raise ValueError(f"科目余额表：科目属性或金额不符 {code}")
    check_group("03 科目余额表期初及期末滚转", (
        check for code, row in annual.items()
        for check in compare_columns(code, row[4:6] + row[8:10],
                                     (*split_balance(opening_totals[code]), *split_balance(row[4] - row[5] + row[6] - row[7])),
                                     TB_MONEY[:2] + TB_MONEY[4:])
    ))
    check_group("04 全账期初、本期、期末试算平衡", (
        (stage, sum(row[column] for row in annual.values()), sum(row[column + 1] for row in annual.values()))
        for stage, column in (("期初", 4), ("本期", 6), ("期末", 8))
    ))

    tagged = [row for row in journal if row[5]]
    if tagged != tables[AUX_GL_SHEET]:
        raise AssertionError("往来逐笔明细与序时账中挂往来的分录不一致")
    aux_movements = journal_totals(tagged, lambda row: (row[3], row[5]))
    expected_keys = {key for key in opening if key[0] in AUX_CODES} | aux_movements.keys()
    if auxiliary.keys() != expected_keys:
        raise ValueError("往来辅助明细表：科目和往来主键范围不一致")
    auxiliary_sums = defaultdict(lambda: [ZERO] * 6)
    for (code, party), row in auxiliary.items():
        if row[1:5] != (*PARTIES[party], code, CHART[code][0]) or min(row[5:]) < ZERO:
            raise ValueError(f"往来辅助明细表：账户属性或金额不合法 {code} {party}")
        auxiliary_sums[code] = [total + value for total, value in zip(auxiliary_sums[code], row[5:], strict=True)]
    check_group("05 往来辅助汇总对科目余额表六列", (
        check for code in sorted(AUX_CODES)
        for check in compare_columns(code, auxiliary_sums[code], annual[code][4:], TB_MONEY)
    ))
    check_group("06 往来逐笔对辅助明细及逐户滚转", (
        check for key, row in auxiliary.items()
        for check in compare_columns(key, row[5:], balance_columns(opening.get(key, ZERO), aux_movements[key]), AUX_MONEY)
    ))
    print(f"   往来逐笔 {len(tagged)} 行与序时账逐行匹配")
    return annual, auxiliary


def verify_monthly(tables, annual):
    journal = tables[GL_SHEET]
    monthly = indexed(tables[MONTH_SHEET], lambda row: (row[0], row[1]), MONTH_SHEET)
    expected_keys = {(date(YEAR, month, 1), code) for month in range(1, 13) for code in CHART}
    if monthly.keys() != expected_keys:
        raise ValueError("月度科目余额表：月份与科目的完整组合不符")
    movements = journal_totals(journal, lambda row: (row[0].replace(day=1), row[3]))
    comparisons = []
    for code, annual_row in annual.items():
        start = annual_row[4:6]
        yearly_debit = yearly_credit = ZERO
        for month in range(1, 13):
            key = date(YEAR, month, 1), code
            monthly_row = monthly[key]
            if monthly_row[2:5] != CHART[code]:
                raise ValueError(f"月度科目余额表：科目属性不符 {key}")
            comparisons.extend(compare_columns(key, monthly_row[5:], balance_columns(start[0] - start[1], movements[key]), TB_MONEY))
            yearly_debit += monthly_row[7]
            yearly_credit += monthly_row[8]
            start = monthly_row[9:11]
            if code in PNL or code == "5101" or (code == "4103" and month == 12):
                comparisons.append((f"{key} 期末结清", sum(start), ZERO))
        comparisons.extend(compare_columns(code, (yearly_debit, yearly_credit, *start), annual_row[6:], TB_MONEY[2:]))
    check_group("07 各月滚存、发生额、月末结转及年度汇总", comparisons)


def verify_audit_cases(tables, annual, auxiliary):
    journal = tables[GL_SHEET]
    tag_activity = journal_totals(journal, lambda row: (row[9], row[3]))

    def movement(tag, code):
        debit, credit = tag_activity[tag, code]
        return debit - credit

    aging = indexed(tables[AGING_SHEET], lambda row: (row[0], row[2], row[4]), AGING_SHEET)
    _, opening_documents = start_ledger()
    origins, rates = {}, {}
    open_amounts = defaultdict(lambda: ZERO)
    for item in opening_documents:
        key = item.code, item.party, item.document
        origins[key], rates[key], open_amounts[key] = item.origin, item.individual_rate, item.opening
    for row in journal:
        if row[3] in {"1122", "1221"}:
            key = row[3], row[5], row[9]
            open_amounts[key] += row[7] - row[8]
            if row[7]:
                origins.setdefault(key, row[0])
    if aging.keys() != {key for key, amount in open_amounts.items() if amount}:
        raise ValueError("账龄明细：未结单据集合与序时账不一致")

    aged_gross, aged_reserves = defaultdict(lambda: ZERO), defaultdict(lambda: ZERO)
    comparisons = []
    for key, row in aging.items():
        code, party, document = key
        days, bucket, method, rate = aging_policy(code, origins[key], rates.get(key))
        if (row[1] != CHART[code][0] or row[3] != PARTIES[party][0] or row[5] != origins[key]
                or row[7:9] != (bucket, method) or row[9] <= ZERO):
            raise ValueError(f"账龄明细：应收键、账龄日期或金额不符 {document}")
        aged_gross[code, party] += row[9]
        aged_reserves[party] += row[11]
        comparisons.append((f"{document} 账龄天数", row[6], days))
        comparisons.append((f"{document} 逐笔原值", row[9], open_amounts[key]))
        comparisons.append((f"{document} 计提比例", row[10], rate))
        comparisons.append((f"{document} 准备金额", row[11], money(row[9] * row[10])))
    for (code, party), row in auxiliary.items():
        if code in {"1122", "1221"}:
            comparisons.append((f"{code}/{party} 应收原值", aged_gross[code, party], row[9] - row[10]))
        elif code == "1231":
            comparisons.append((f"{code}/{party} 坏账准备", aged_reserves[party], row[10] - row[9]))
    comparisons.extend((
        ("个别认定补提", movement("ECL-C004", "6702"), money(84000)),
        ("核销应收", movement("AR-WO-05", "1122"), money(-90000)),
        ("核销准备", movement("AR-WO-05", "1231"), money(90000)),
        ("坏账准备转回", movement("ECL-C006", "6702"), money(-23000)),
    ))
    operating_credit_loss = sum((row[7] - row[8] for row in journal if row[3] == "6702" and row[11] == "经营"), ZERO)
    bad_debt = annual["1231"]
    comparisons.append(("坏账准备滚存对信用减值损益及核销", bad_debt[9],
                        bad_debt[5] + operating_credit_loss - movement("AR-WO-05", "1231")))
    allowance_events = journal_totals(journal, lambda row: (row[1], row[3]))
    for row in journal:
        if row[3] == "1231":
            opposite = "1122" if row[9] == "AR-WO-05" else "6702"
            other_debit, other_credit = allowance_events[row[1], opposite]
            comparisons.extend(((f"{row[1]} 坏账准备借方对应贷方", row[7], other_credit),
                                (f"{row[1]} 坏账准备贷方对应借方", row[8], other_debit)))
    check_group("08 账龄、坏账准备、减值损益与核销", comparisons)

    check_group("09 跌价准备和发出商品成本", (
        ("旧批准备补提", movement("INV-OLD", "6701"), OLD_FG_COST - OLD_FG_NRV - OLD_FG_OPEN_RESERVE),
        ("旧批准备计提分录", tag_activity["INV-OLD", "1471"][1], OLD_FG_COST - OLD_FG_NRV - OLD_FG_OPEN_RESERVE),
        ("旧批准备转销分录", tag_activity["INV-OLD", "1471"][0], OLD_FG_COST - OLD_FG_NRV),
        ("旧批净结转成本", movement("INV-OLD", "6401"), OLD_FG_NRV),
        ("旧批发出商品期末余额", movement("INV-OLD", "1406"), ZERO),
        ("原材料期末准备", RM_OPEN_RESERVE - movement("INV-RM", "1471"), RM_COST - RM_NRV),
        ("库存商品期末准备", -movement("INV-FG", "1471"), FG_COST - FG_NRV),
        ("原材料减值损益", movement("INV-RM", "6701"), RM_COST - RM_NRV - RM_OPEN_RESERVE),
        ("库存商品减值损益", movement("INV-FG", "6701"), FG_COST - FG_NRV),
        ("跌价准备期初", annual["1471"][5], OLD_FG_OPEN_RESERVE + RM_OPEN_RESERVE),
        ("跌价准备全年转销", annual["1471"][6], OLD_FG_COST - OLD_FG_NRV),
        ("跌价准备全年计提", annual["1471"][7], OLD_FG_COST - OLD_FG_NRV - OLD_FG_OPEN_RESERVE
         + RM_COST - RM_NRV - RM_OPEN_RESERVE + FG_COST - FG_NRV),
        ("跌价准备期末", annual["1471"][9], RM_COST - RM_NRV + FG_COST - FG_NRV),
    ))
    check_group("10 销售及采购截止性样本", (
        ("待验收在发出商品列账", movement("CUT-S01", "1406"), CUTOFF_SHIPPED_COST),
        ("待验收对应本年收入", movement("CUT-S01", "6001"), ZERO),
        ("待验收对应本年销售成本", movement("CUT-S01", "6401"), ZERO),
        ("已验收但次年开票收入", -movement("CUT-S02", "6001"), CUTOFF_ACCEPTED_REVENUE),
        ("已验收结转的销售成本", movement("CUT-S02", "6401"), money("450382.47")),
        ("暂估采购入库", movement("CUT-P01", "1403"), CUTOFF_PURCHASE),
        ("暂估采购应付", -movement("CUT-P01", "2202"), CUTOFF_PURCHASE),
        ("暂估采购当期进项税", movement("CUT-P01", "2221"), ZERO),
    ))
    cutoff_dates = {"CUT-S01": date(YEAR, 12, 29), "CUT-P01": date(YEAR, 12, 30), "CUT-S02": YEAR_END}
    if any(row[0] != cutoff_dates[row[9]] for row in journal if row[9] in cutoff_dates):
        raise ValueError("截止性样本：序时账的记账日与样本设定不一致")

    jobs = indexed(tables[COST_SHEET], lambda row: row[1], COST_SHEET)
    comparisons = []
    monthly_cost = defaultdict(list)
    for job, (month, _, _, hours, opening, material, labor, overhead, completed, closing) in jobs.items():
        monthly_cost[month.month].append((job, hours, overhead))
        comparisons.extend((
            (f"{job} 直接材料", material, -movement(job, "1403")),
            (f"{job} 直接人工", labor, -movement(job, "2211")),
            (f"{job} 分配制造费用", overhead, -movement(job, "5101")),
            (f"{job} 完工结转", completed, movement(job, "1405")),
            (f"{job} 在产品滚存", closing, opening + material + labor + overhead - completed),
        ))
    for month, entries in sorted(monthly_cost.items()):
        pool = movement(f"MOH-{month:02d}", "5101")
        hours = sum(item[1] for item in entries)
        job_a, hours_a, overhead_a = entries[0]
        comparisons.append((f"{job_a} 工时分配", overhead_a, money(pool * hours_a / hours)))
        comparisons.append((f"{month}月制造费用分配完整性", sum(item[2] for item in entries), pool))
    comparisons.extend((
        ("期初在产品", sum(row[4] for row in jobs.values()), annual["5001"][4]),
        ("期末在产品", sum(row[9] for row in jobs.values()), annual["5001"][8]),
    ))
    check_group("11 生产成本、制造费用与完工入库", comparisons)


def verify(path):
    tables = read_fixture(path)
    annual, auxiliary = verify_core(tables)
    verify_monthly(tables, annual)
    verify_audit_cases(tables, annual, auxiliary)
    return tables


def export_audit_flow_inputs(folder, tables):
    """将同一账套投影成现有 demo_kingdee 适配器所需的两个文件。"""
    from adapters.demo_kingdee import GL_COLUMNS, TB_COLUMNS

    folder.mkdir(parents=True, exist_ok=True)
    by_code = defaultdict(list)
    for row in tables[AUX_SHEET]:
        name, code, account = row[1], row[3], row[4]
        by_code[code].append((code, account, 1, CHART[code][2], *row[5:], name))
    source_tb = []
    for code, account, _, direction, *values in tables[TB_SHEET]:
        source_tb.append((code, account, 1, direction, *values, ""))
        source_tb.extend(by_code[code])
    source_gl = [(row[0], row[1], row[2], row[3], row[7], row[8], row[6], row[11]) for row in tables[GL_SHEET]]
    tb_path, gl_path = folder / "fixture_tb_2025.xlsx", folder / "fixture_gl_2025.xlsx"
    tb_spec = SheetSpec(tuple(TB_COLUMNS.values()), (15, 21, 12, 12, 16, 16, 16, 16, 16, 16, 33), 5, 10)
    gl_spec = SheetSpec((*GL_COLUMNS.values(), "业务阶段"), (15, 20, 49, 15, 16, 16, 33, 14), 5, 6, (1,))
    with TemporaryDirectory(dir=folder) as tmp:
        staged_tb, staged_gl = Path(tmp) / tb_path.name, Path(tmp) / gl_path.name
        write_workbook(staged_tb, {TB_SHEET: source_tb}, {TB_SHEET: tb_spec})
        write_workbook(staged_gl, {GL_SHEET: source_gl}, {GL_SHEET: gl_spec})
        staged_tb.replace(tb_path)
        staged_gl.replace(gl_path)
    print(f"audit-flow 输入 {tb_path} 和 {gl_path}")


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=Path(FILENAME), help="生成或校验的 XLSX 文件名")
    parser.add_argument("--verify-only", action="store_true", help="重新校验已导出的多表夹具")
    parser.add_argument("--audit-flow-dir", type=Path, help="可选。另存兼容输入，运行 audit-flow 时使用 data/mock/ 下的目录")
    args = parser.parse_args(argv)
    path = args.output.resolve()
    if path.suffix.lower() != ".xlsx":
        parser.error("--output 须使用 .xlsx 扩展名")

    if args.verify_only:
        tables = verify(path)
    else:
        tables = build_fixture()
        path.parent.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=path.parent) as tmp:
            staged = Path(tmp) / path.name
            write_workbook(staged, tables, SHEETS)
            saved = verify(staged)
            if saved != tables:
                raise AssertionError("Excel 回读值与生成数据不完全一致")
            staged.replace(path)
    if args.audit_flow_dir is not None:
        export_audit_flow_inputs(args.audit_flow_dir, tables)
    print(f"PASS | {len(tables[TB_SHEET])} 个科目，{len(tables[GL_SHEET])} 条分录，{len(tables[AUX_SHEET])} 条往来余额")
    print(path)


if __name__ == "__main__":
    main()

"""Fill a securities annex and roll the booked amounts up by instrument class."""

from collections import defaultdict
from dataclasses import dataclass

from openpyxl.utils import get_column_letter

from core.excel_writer import literal
from core.fillers.base_filler import BalanceCheck, SubjectLayout, sheet_ref
from core.schema import TB_SHEET, ZERO, AuditError, account_code, optional_text, text_value
from core.validation import turnover_issues
from core.workpaper_data import AMOUNT_FORMAT


ANNEX_COLUMNS = ("W", "X", "Y", "Z", "AA", "AB", "AC", "AD")
DETAIL_COLUMNS = "BCEFHIKL"
SOURCE_HEADERS = ("券种", "证券名称", "账面项目", "科目编码", "科目名称", "辅助核算", "标准余额表行号",
                  "明细表附表行号", "期初净额", "本期借方", "本期贷方", "期末净额")
CATEGORIES = {"债券": "债券", "债券投资": "债券", "股票": "股票", "股票投资": "股票"}
COMPONENTS = {"成本": "成本", "投资成本": "成本", "公允价值变动": "公允价值变动",
              "公允价值变动损益": "公允价值变动"}
SECTIONS = (("债券", 9, 14, 9, 8), ("股票", 19, 24, 10, 9))


def source_amounts(row):
    return row.open_debit - row.open_credit, row.period_debit, row.period_credit, row.close_debit - row.close_credit


def security_key(ledger, row):
    names = []
    code = row.account_code
    while code in ledger.parents:
        names.append(ledger.name(code))
        code = ledger.parents[code]
    category = {CATEGORIES[name] for name in names if name in CATEGORIES}
    component = {COMPONENTS[name] for name in names if name in COMPONENTS}
    security = {name for name in names if name not in CATEGORIES and name not in COMPONENTS}
    if row.aux_name is not None:
        security = {row.aux_name} if row.aux_name not in CATEGORIES and row.aux_name not in COMPONENTS else security
    if len(category) == len(component) == len(security) == 1:
        return next(iter(category)), next(iter(security)), next(iter(component))
    return None


def confirmed_mapping(mapping):
    if mapping is None:
        return {}
    try:
        result = {}
        for key, value in mapping.items():
            if not isinstance(key, tuple) or not isinstance(value, tuple):
                raise ValueError
            code, aux = key
            category, name, component = value
            if category not in {"债券", "股票"} or component not in {"成本", "公允价值变动"}:
                raise ValueError
            result[account_code(code), optional_text(aux) or None] = category, text_value(name), component
        if len(result) != len(mapping):
            raise ValueError
        return result
    except (AttributeError, TypeError, ValueError):
        raise AuditError("证券映射须为 (标准科目编码, 辅助核算或 None) 到 (券种, 证券名称, 账面项目) 的字典。") from None


@dataclass(frozen=True)
class SecuritiesLayout(SubjectLayout):
    sources: tuple

    def write_sources(self, book):
        sheet = book.create_sheet("证券刷数来源")
        sheet.append(SOURCE_HEADERS)
        for row, record in enumerate(self.sources, 2):
            for column, value in enumerate(record, 1):
                cell = sheet.cell(row, column)
                literal(cell, value)
                if column >= 9:
                    cell.number_format = AMOUNT_FORMAT
        sheet.freeze_panes = "D2"
        sheet.auto_filter.ref = sheet.dimensions
        for column, width in enumerate((15, 28, 19, 18, 24, 24, 18, 20, 16, 16, 16, 16), 1):
            sheet.column_dimensions[get_column_letter(column)].width = width


class SecuritiesSections:
    def __init__(self, writer, ledger, codes, normal_balance):
        self.writer, self.ledger, self.codes = writer, ledger, codes

    def group_sources(self):
        instruments = defaultdict(lambda: defaultdict(lambda: [ZERO] * 8))
        mapping = confirmed_mapping(self.ledger.data.security_mapping)
        sources, issues = [], []
        for code in self.codes:
            for line, row in self.ledger.leaves[code]:
                amounts = source_amounts(row)
                key = mapping.get((row.account_code, row.aux_name)) or security_key(self.ledger, row)
                if key is None:
                    sources.append((None, None, None, row, line, amounts))
                    if any(amounts):
                        issues.append((f"{TB_SHEET}!A{line}", "证券明细缺少明确的券种、证券名称或成本/公允价值变动映射，待人工核对。", None))
                    continue
                category, name, component = key
                booked = instruments[category][name]
                start = int(component == "公允价值变动")
                for column, amount in zip(range(start, 8, 2), amounts, strict=True):
                    booked[column] += amount
                sources.append((category, name, component, row, line, amounts))
        return instruments, sources, issues

    def fill_annex(self, spec, category, first, total, records):
        self.writer.grid(spec, first, 1, ((i, name) for i, name in enumerate(records, 1)))
        self.writer.grid(spec, first, 23, records.values())
        display = ({9: lambda r: f"=SUM(W{r}:X{r})", 12: lambda r: f"=AD{r}"} if category == "债券" else
                   {6: lambda r: f"=W{r}", 7: lambda r: f"=X{r}", 11: lambda r: f"=AC{r}", 12: lambda r: f"=AD{r}"})
        for column, formula in display.items():
            self.writer.grid(spec, first, column, ((formula(r),) for r in range(first, first + len(records))), (0,))
        self.writer.grid(spec, total, 23, [tuple(f"=SUM({col}{first}:{col}{total - 1})" for col in ANNEX_COLUMNS)], range(8))

    def populate(self):
        writer, ledger = self.writer, self.ledger
        annex, detail, guide = (writer.blueprint.role(role) for role in ("annex", "detail", "summary"))
        instruments, sources, issues = self.group_sources()
        writer.expand_sections(annex, ((total - 1, len(instruments[kind]) - (total - first))
                                       for kind, first, total, _, _ in SECTIONS))
        checks, annex_rows, subtotals = [], {}, {}
        for kind, first, total, _, _ in SECTIONS:
            first, total = writer.moved_row(first), writer.moved_row(total)
            records = instruments[kind]
            self.fill_annex(annex, kind, first, total, records)
            annex_rows.update(((kind, name), row) for row, name in enumerate(records, first))
            totals = [sum((amounts[i] for amounts in records.values()), ZERO) for i in range(8)]
            subtotals[kind] = total, totals
            checks.extend(BalanceCheck((annex.name, f"{col}{total}"), amount, "附表账面小计与证券来源不一致")
                          for col, amount in zip(ANNEX_COLUMNS, totals, strict=True))
            checks.append(BalanceCheck((annex.name, f"{'I' if kind == '债券' else 'H'}{total}"),
                                       totals[0] + totals[1], "附表期初小计与账面余额不一致"))
            if kind == "股票":
                checks.append(BalanceCheck((annex.name, f"M{total}"), totals[6] + totals[7],
                                           "股票附表期末小计与账面余额不一致"))
        for kind, _, _, detail_row, _ in SECTIONS:
            total, amounts = subtotals[kind]
            writer.grid(detail, detail_row, 1, [(kind,)])
            for dest, col, value in zip(DETAIL_COLUMNS, ANNEX_COLUMNS, amounts, strict=True):
                formula = "=" + sheet_ref(annex.name, f"{col}{total}")
                writer.grid(detail, detail_row, ord(dest) - ord("A") + 1, [(formula,)], (0,))
                checks.append(BalanceCheck((detail.name, f"{dest}{detail_row}"), value, "明细表与附表券种小计不一致"))
        for kind, _, _, detail_row, guide_row in SECTIONS:
            label, opening, closing = (sheet_ref(detail.name, f"{col}{detail_row}") for col in "ADM")
            adjustment = sheet_ref(detail.name, f"N{detail_row}:O{detail_row}")
            writer.grid(guide, guide_row, 1, [(f"={label}", f"={opening}", f"={closing}", f"=SUM({adjustment})")], range(4))
            _, amounts = subtotals[kind]
            checks.extend((BalanceCheck((guide.name, f"B{guide_row}"), amounts[0] + amounts[1], "导引表期初与明细表不一致"),
                           BalanceCheck((guide.name, f"C{guide_row}"), amounts[6] + amounts[7], "导引表期末与明细表不一致")))
        controls = [source_amounts(ledger.data.tb[line - 2]) for code in self.codes for line in ledger.current.roots[code]]
        balances = [sum(column, ZERO) for column in zip(*controls, strict=True)]
        checks.extend(BalanceCheck((detail.name, f"{col}19"), amount, "明细合计与科目余额表控制数不一致")
                      for col, amount in zip("DGJM", balances, strict=True))
        checks.extend((BalanceCheck((guide.name, "B15"), balances[0], "导引表期初合计与科目余额表不一致"),
                       BalanceCheck((guide.name, "C15"), balances[3], "导引表期末合计与科目余额表不一致")))
        provenance = tuple((category or "[待人工核查]", name, component, row.account_code, row.account_name, row.aux_name,
                            line, annex_rows.get((category, name)), *amounts)
                           for category, name, component, row, line, amounts in sources)
        issues.extend(turnover_issues(ledger, self.codes))
        issues.extend(ledger.grain_issues(set(self.codes)))
        return SecuritiesLayout(frozenset(writer.retained | writer.generated), tuple(checks), tuple(issues),
                                ((guide.name, "C15"), (detail.name, "M19"), balances[3]), (), provenance)

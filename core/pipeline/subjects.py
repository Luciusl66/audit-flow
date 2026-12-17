"""Resolve blueprint ownership and adapt both template layouts to one workflow."""

from contextlib import contextmanager
from dataclasses import dataclass, replace

from core.blueprint import XLS_ARCHETYPES, Blueprint, load_blueprint, load_blueprints, matches_code
from core.cash_workpaper import CashWorkbookWriter, cash_category
from core.excel_writer import ExcelWriter
from core.fill_workpaper import DETAIL, SUMMARY, Coverage, select_coverage, workpaper_writer
from core.fillers import make_filler
from core.fillers.base_filler import BalanceCheck
from core.legacy_xls import LegacyXlsWriter
from core.reconcile import check_batch_coverage, check_calculated, check_coverage, check_cross, check_excel, check_subject
from core.schema import AuditError, account_code
from core.section_writer import NativeSectionWriter
from core.validation import receivable_issues, turnover_issues


DATA_ONLY_WRITERS = {"cash_sections": CashWorkbookWriter, "securities_sections": NativeSectionWriter,
                     **dict.fromkeys(XLS_ARCHETYPES, LegacyXlsWriter)}


def select_subjects(value, blueprints, ledger, allowance_pairs=None):
    value = value.strip().upper()
    if value == "ALL":
        requested = tuple(key for key, blueprint in blueprints.items() if not blueprint.explicit_only)
    else:
        by_index = {blueprint.workpaper_code: key for key, blueprint in blueprints.items() if blueprint.workpaper_code}
        by_index.update({key: key for key, blueprint in blueprints.items() if blueprint.explicit_only})
        try:
            codes = (account_code(entry) for entry in value.split(","))
            requested = tuple(dict.fromkeys(by_index.get(code, code) for code in codes))
        except ValueError:
            raise AuditError("--subjects 须为科目编码、逗号分隔编码或 ALL。") from None
        if any(code not in blueprints for code in requested):
            raise AuditError("--subjects 包含蓝图未配置的科目。")
    selected, owners, skipped = {}, {}, []
    for code in requested:
        blueprint = blueprints[code]
        comparable = cash_category if blueprint.archetype == "cash_sections" else None
        accounts = tuple(root for root in ledger.current.roots
                         if matches_code((comparable(root) or root) if comparable else root, blueprint.account_codes))
        if not accounts:
            if value != "ALL":
                raise AuditError("指定科目在本期 TB 中没有匹配科目。")
            skipped.append(code)
            continue
        if blueprint.archetype in XLS_ARCHETYPES:
            paired = tuple(root for root in ledger.current.roots if root not in accounts and
                           (targets := (allowance_pairs or {}).get(root)) and
                           all(matches_code(target, blueprint.account_codes) for target in targets))
            accounts += paired
        if owners.keys() & set(accounts):
            raise AuditError("本次科目蓝图范围重叠。请检查 account_codes。")
        selected[code] = blueprint, accounts
        owners.update(dict.fromkeys(accounts, code))
    if not selected:
        raise AuditError("本期 TB 没有与本次底稿蓝图匹配的科目。")
    return selected, owners, skipped


def legacy_movements(data, coverage, layout):
    """Check both cached schedules independently, including offsetting movements."""
    if len(coverage.root_rows) != 1:
        return
    root = data.tb[coverage.root_rows[0] - 2]
    amounts = root.open_debit - root.open_credit, root.period_debit, root.period_credit
    for offset, (column, expected) in enumerate(zip("CDE", amounts, strict=True)):
        yield BalanceCheck((SUMMARY, f"B{layout.summary_start + offset}"), expected, "审定表与 TB 控制数不一致")
        yield BalanceCheck((DETAIL, f"{column}{layout.detail_total}"), expected, "明细表合计与 TB 控制数不一致")


@dataclass(frozen=True)
class Subject:
    code: str
    blueprint: Blueprint
    accounts: tuple[str, ...]
    legacy: Coverage | None = None

    @property
    def data_only(self):
        return self.blueprint.archetype in DATA_ONLY_WRITERS

    @contextmanager
    def prepare(self, args, scratch, ledger):
        if self.legacy is not None:
            with workpaper_writer(args.engine, self.blueprint, scratch, args.timeout) as writer:
                layout, actual = writer.populate(ledger.data, self.legacy, self.code)
                yield writer, layout, actual
        else:
            writer_type = DATA_ONLY_WRITERS.get(self.blueprint.archetype)
            workbook = (writer_type(self.blueprint, scratch, args.timeout) if writer_type else
                        ExcelWriter(args.engine, self.blueprint, scratch, args.timeout))
            with workbook as writer:
                layout = make_filler(writer, ledger, self.accounts).populate()
                yield writer, layout, writer.apply()

    def evaluate(self, data, layout, actual, calculation):
        if self.legacy is not None:
            cross, balances = check_cross(data, self.legacy, layout, calculation)
            check_calculated(cross, calculation, legacy_movements(data, self.legacy, layout))
            cross.scope += " 核对应收明细期初及本期借贷发生额。"
        else:
            cross, balances = check_subject(layout, calculation)
            if self.blueprint.archetype == "cash_sections":
                cross.scope = "逐行及逐类核对货币资金明细表、导引表与科目余额表，差额须为 0.00。"
            if self.blueprint.archetype == "notes_receivable":
                cross.scope = "按银行及商业承兑汇票核对明细、导引和余额表。明细准备为借方净额，导引准备为贷方净额。"
            if self.blueprint.archetype in {"receivable_original", "prepayments"}:
                cross.scope = "逐客商核对明细与余额表。导引表仅在取得完整账龄来源的期间执行分档勾稽。"
            if self.blueprint.template.suffix == ".xls":
                for position, message in layout.warnings:
                    cross.add(position, message, warning=True)
        cross.scope += " 核对所选科目 GL 与 TB 的可比借贷发生额。"
        health = (layout.check_health(actual, calculation) if self.blueprint.archetype == "cash_sections"
                  else check_excel(layout, actual, calculation))
        return cross, health, balances


def verify_output_name(value, subjects):
    if value is not None and (len(subjects) != 1 or value != subjects[0].blueprint.output_name):
        if len(subjects) == 1:
            raise AuditError(f"输出文件名须沿用底稿编号和报表项目。应使用 {subjects[0].blueprint.output_name}。")
        raise AuditError("--out 只可用于单份底稿。")


def plan_subjects(args, ledger, ar_account, allowance_pairs=None):
    data = ledger.data
    if args.subjects is None:
        coverage = select_coverage(data, ar_account, ledger=ledger)
        issues = (*coverage.grain_issues, *turnover_issues(ledger, (ar_account,)),
                  *receivable_issues(data, coverage))
        subject = Subject(ar_account, load_blueprint(), (ar_account,), replace(coverage, grain_issues=issues))
        verify_output_name(getattr(args, "out", None), (subject,))
        return (subject,), {ar_account: ar_account}, (), check_coverage(data, coverage)

    blueprints = load_blueprints()
    selected, owners, skipped = select_subjects(args.subjects, blueprints, ledger, allowance_pairs)
    subjects = tuple(Subject(code, blueprint, accounts) for code, (blueprint, accounts) in selected.items())
    verify_output_name(getattr(args, "out", None), subjects)
    return subjects, owners, tuple(blueprints[code].output_stem for code in skipped), check_batch_coverage(data, ledger, owners)

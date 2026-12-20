"""One local pipeline for the original AR layout and blueprint-driven batches."""

from argparse import Namespace
from contextlib import closing
from dataclasses import dataclass
from functools import partial
from pathlib import Path

from openpyxl import Workbook

from core.accounts import Ledger
from core.cas_checker import CasReport, opening_suggestions, scan_counterparties, scan_routed, scan_tb
from core.excel_writer import finish_openpyxl
from core.master_tb import MASTER_FILE, build_master, check_master
from core.pipeline.calculation import calculation_for, verify_native_save
from core.pipeline.publication import publish_batch, publish_single, staging_area
from core.pipeline.subjects import plan_subjects
from core.recalc import formulas
from core.reconcile import (
    BATCH_COMPARISON_HEADERS, Gate, check_conservation, check_excel, check_opening, combine_gates,
    console_lines, gates_passed, opening_differences, write_report,
)
from core.reports.console import print_batch
from core.schema import TB_SHEET
from core.validation import check_gl_conservation


@dataclass(frozen=True)
class RunContext:
    options: Namespace
    ledger: Ledger
    ar_account: str
    account_names: dict | None
    allowance_pairs: dict | None
    output: Path
    show_amounts: bool

    @property
    def batch(self):
        return self.options.subjects is not None


@dataclass(frozen=True)
class SubjectResult:
    code: str
    cross: Gate
    health: Gate
    opening: Gate
    balances: tuple
    path: Path
    groups: CasReport
    output_name: str


def screen(context, owners, subjects):
    args, ledger = context.options, context.ledger
    if args.cas_routed:
        codes = tuple(ledger.by_code)
        if context.batch:
            codes = tuple(dict.fromkeys((*owners, *(code for code in codes if ledger.owner(code) in owners))))
        return scan_routed(
            ledger.data, codes, account_names=context.account_names,
            complete_vouchers=args.complete_vouchers, period_closed=args.period_closed,
            currency_exchange_closed=args.currency_closed, account_pairs=context.allowance_pairs,
        ).as_report()
    # Batch counterparty schedules screen grouped balances in place of individual rows.
    excluded = frozenset(f"{TB_SHEET}!{line}" for subject in subjects
                         if subject.legacy is None and subject.blueprint.archetype == "counterparty_tb"
                         for code in subject.accounts for line, _ in ledger.members[code])
    return CasReport(*scan_tb(ledger.data.tb, context.ar_account, account_pairs=context.allowance_pairs,
                              exclude_reclass=excluded))


def generate_subject(context, subject, scratch, shared, controls, differences, report):
    args, ledger = context.options, context.ledger
    if context.batch:
        differences = tuple(item for item in differences if ledger.owner(item.code) in subject.accounts)
        report = report.for_subjects(ledger, subject.accounts)
    opening = check_opening(ledger.data, differences)
    native = args.engine == "xlwings"
    with subject.prepare(args, scratch, ledger) as (writer, layout, actual):
        calculation = calculation_for(args, writer.stage, actual, native_writer=native)
        evaluate = partial(subject.evaluate, ledger.data, layout, actual)
        cross, health, balances = evaluate(calculation)
        gates = (*shared, cross, health, opening)
        groups = CasReport({}, ())
        if context.batch:
            groups = CasReport(*scan_counterparties(layout.counterparty_groups, context.ar_account,
                                                     quantify=not args.cas_routed))
            report = report.merge(groups.rules, groups.findings)
        headers = {"comparison_headers": BATCH_COMPARISON_HEADERS} if context.batch else {}
        write_report(writer.book, gates, controls, balances, calculation, **headers)
        report.merge(*opening_suggestions(differences)).write(writer.book)
        final = writer.finish(calculation)
        if native:
            verify_native_save(final, actual, calculation, evaluate, (cross, health, balances))
    return SubjectResult(subject.code, cross, health, opening, balances, final, groups, subject.blueprint.output_name)


def finish_batch(context, scratch, owners, skipped, shared, controls, differences, report, results):
    ledger = context.ledger
    report = report.for_subjects(ledger, owners, master=True)
    staged = []
    for item in results:
        report = report.merge(item.groups.rules, item.groups.findings)
        staged.append((item.path, item.output_name))
    roll_rules, roll_findings = opening_suggestions(differences)
    report = report.merge(roll_rules, roll_findings)
    with closing(Workbook()) as book:
        names = {item.code: Path(item.output_name).stem for item in results}
        report_items = {code: names[subject] for code, subject in owners.items()}
        layout = build_master(book, ledger, report_items, report.proposals(), context.account_names)
        actual = formulas(book)
        stage = scratch / MASTER_FILE
        book.save(stage)
        calculation = calculation_for(context.options, stage, actual)
        master = check_master(layout, calculation)
        master_health = check_excel(layout, actual, calculation)
        cross = combine_gates([*(item.cross for item in results), master])
        health = combine_gates([*(item.health for item in results), master_health])
        gates = (*shared, cross, health, check_opening(ledger.data, differences))
        write_report(book, gates, controls, None, calculation)
        report.write(book, master=True)
        staged.append((finish_openpyxl(book, stage, actual, calculation.caches), MASTER_FILE))
    passed = gates_passed(gates)
    destinations = publish_batch(context.output, staged, passed, scratch)
    print_batch(gates, controls, results, skipped, roll_findings, master, master_health,
                layout, calculation, context.show_amounts)
    return passed, destinations


def run_generation(context, tb_source, gl_source):
    ledger = context.ledger
    subjects, owners, skipped, coverage = plan_subjects(context.options, ledger, context.ar_account)
    conservation, controls = check_conservation(ledger.data, *tb_source)
    check_gl_conservation(conservation, ledger.data, gl_source)
    shared = conservation, coverage
    differences = opening_differences(ledger)
    single_name = None if context.batch else context.options.out
    with staging_area(context.output, single_name) as scratch:
        report = screen(context, owners, subjects)
        results = []
        for index, subject in enumerate(subjects, 1):
            folder = scratch / f"subject-{index}"
            folder.mkdir()
            results.append(generate_subject(context, subject, folder, shared, controls, differences, report))
        if context.batch:
            passed, paths = finish_batch(context, scratch, owners, skipped, shared, controls, differences, report, results)
        else:
            result, = results
            gates = (*shared, result.cross, result.health, result.opening)
            passed = gates_passed(gates)
            if single_name is not None:
                paths = [publish_single(context.output, result.path, result.output_name, passed)]
            else:
                paths = publish_batch(context.output, [(result.path, result.output_name)], passed, scratch)
            for line in console_lines(gates, controls, result.balances, show_amounts=context.show_amounts):
                print(line)
    for path in paths:
        print(f"data/output/{path.relative_to(context.output).as_posix()}")
    return 0 if passed else 1

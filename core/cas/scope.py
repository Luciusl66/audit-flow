"""Assign evidence and pending checks to subjects before rendering a report."""

from dataclasses import dataclass, replace
import re

from core.cas.common import CoverageGap, Finding, Rule
from core.schema import GL_SHEET, TB_SHEET


def finding_row(position):
    """Read old callers' positional evidence. New evidence carries scope_codes."""
    if not isinstance(position, str):
        return None
    match = re.fullmatch(rf"({TB_SHEET}|{GL_SHEET})!([1-9][0-9]{{0,6}})(?:（组内 [1-9][0-9]* 行）)?", position)
    if match is None or int(match[2]) < 2:
        return None
    return match[1], int(match[2]) - 2


def scoped_findings(data, ledger, codes, findings, *, master=False):
    sources = {TB_SHEET: data.tb, GL_SHEET: data.gl}
    for finding in findings:
        if master and finding.ledger_wide:
            yield finding
            continue
        if finding.scope_codes:
            if any(ledger.owner(code) in codes for code in finding.scope_codes):
                yield finding
            continue
        location = finding_row(finding.position)
        if location is not None:
            sheet, index = location
            records = sources[sheet]
            if index < len(records) and ledger.owner(records[index].account_code) not in codes:
                continue
        yield finding


@dataclass(frozen=True)
class CasReport:
    rules: dict[str, Rule]
    findings: tuple[Finding, ...]
    coverage: tuple[CoverageGap, ...] = ()

    def for_subjects(self, ledger, codes, *, master=False):
        owners = frozenset(codes)
        selected = tuple(scoped_findings(ledger.data, ledger, owners, self.findings, master=master))
        pending = []
        for item in self.coverage:
            scope = tuple(code for code in item.scope_codes if ledger.owner(code) in owners)
            if scope or not item.scope_codes:
                pending.append(replace(item, scope_codes=scope))
        return CasReport(self.rules, selected, tuple(pending))

    def merge(self, rules, findings):
        return CasReport({**self.rules, **rules}, (*self.findings, *findings), self.coverage)

    def proposals(self):
        """Prefer the group for overlapping reclassifications. Keep every observation."""
        covered = {(source, item.debit, item.credit, item.draft_amount)
                   for item in self.findings if item.debit and item.credit and item.entry_type.startswith("RJE")
                   for source in item.group_sources}
        candidates = []
        for item in self.findings:
            if not (item.debit or item.credit or item.entry_type.startswith("RJE")):
                continue
            if (not item.group_sources and item.entry_type.startswith("RJE")
                    and (item.position, item.debit, item.credit, item.draft_amount) in covered):
                continue
            candidates.append(item)
        return tuple(dict.fromkeys(candidates))

    def write(self, book, *, master=False):
        from core.reports.cas import write_cas_sheet

        write_cas_sheet(book, self.rules, self.findings, coverage=self.coverage, master=master)

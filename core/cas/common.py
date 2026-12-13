"""Records and balance selection shared by general and routed checks."""

from dataclasses import dataclass, field
from decimal import Decimal
from itertools import chain
from typing import Literal

from core.accounts import leaf_rows
from core.schema import StandardTB, account_code


@dataclass(frozen=True)
class Rule:
    prefixes: tuple[str, ...]
    label: str
    basis: str
    review: str
    debit: str = ""
    credit: str = ""


@dataclass(frozen=True)
class Finding:
    rule_id: str
    position: str
    subject: str
    balance: Decimal | None
    detail: str
    entry_type: str = "待核对"
    debit: str = ""
    credit: str = ""
    draft_amount: Decimal | None = None
    gross: Decimal | None = None
    scope_codes: tuple[str, ...] = field(default=(), kw_only=True, compare=False, repr=False)
    group_sources: tuple[str, ...] = field(default=(), kw_only=True, compare=False, repr=False)
    ledger_wide: bool = field(default=False, kw_only=True, compare=False, repr=False)


@dataclass(frozen=True)
class Observation:
    position: str
    label: str
    balance: Decimal | None
    variables: dict[str, str]
    scope_codes: tuple[str, ...] = ()


@dataclass(frozen=True)
class CoverageGap:
    kind: Literal["deferred", "unmatched", "stub", "manual"]
    label: str
    reason: str
    scope_codes: tuple[str, ...] = ()  # Empty only for ledger-wide checks.


def code_list(values):
    if not isinstance(values, (list, tuple)) or not values:
        raise ValueError
    return tuple(dict.fromkeys(account_code(value) for value in values))


def matches(record, prefix):
    code = record.account_code
    return code == prefix or code.startswith(prefix) and (record.level > 1 or len(prefix) == 1)


def net(record: StandardTB) -> Decimal:
    return record.close_debit - record.close_credit


def subjects(rows, prefixes):
    return leaf_rows((index, record) for index, record in rows
                     if any(matches(record, prefix) for prefix in prefixes))


def subject(record):
    return " / ".join(filter(None, (record.account_code, record.account_name, record.aux_name)))


def allowance_accounts(group, gross_codes, gross_rows):
    return tuple(sorted(set(gross_codes) | {record.account_code for _, record in chain(group, gross_rows)}))

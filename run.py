"""CLI for local workpaper generation and privacy-preserving profiling."""

import argparse
from contextlib import redirect_stderr, redirect_stdout
from dataclasses import replace
import json
import os
from pathlib import Path
import re
import sys
import warnings

from adapters.base_adapter import gl_source_totals, require_audit_source, source_totals
from core.accounts import Ledger
from core.cas_checker import finding_row, scoped_findings
from core.cas_routing import confirmed_account_names
from core.masker import main as probe_main, safe_path
from core.master_tb import MASTER_FILE
from core.pipeline.calculation import native_calculation
from core.pipeline.publication import publish_batch
from core.pipeline.runner import RunContext, run_generation
from core.pipeline.subjects import select_subjects
from core.schema import AuditError, account_code, validate

# Existing Python callers can continue importing the original CLI helpers.
__all__ = ("ROOT", "main", "generate", "parse_args", "store", "load_adapter", "load_account_names",
           "native_calculation", "publish_batch", "select_subjects", "finding_row", "scoped_findings")

ROOT = Path(__file__).resolve().parent


class Parser(argparse.ArgumentParser):
    def error(self, message):
        self.exit(2, "FAILED\n命令参数无效。请使用 --help 查看用法。\n")


def positive_integer(value):
    number = int(value)
    if number < 1:
        raise argparse.ArgumentTypeError("expected a positive integer")
    return number


def parse_args(argv):
    parser = Parser(description="合成演示请用 python run.py demo，受保护工作区请用 workspace。以下为旧版合成样例参数")
    parser.add_argument("--adapter", required=True, help="仅限内置合成样例 demo_kingdee")
    parser.add_argument("--tb", required=True, type=Path)
    parser.add_argument("--gl", required=True, type=Path)
    parser.add_argument("--prior-tb", type=Path, help="可选的上年审定期末余额表")
    parser.add_argument("--subjects", help="指定科目编码、用逗号分隔的多个编码，或 ALL")
    parser.add_argument("--ar-account", help="应收账款的一级科目编码，默认取 Adapter")
    parser.add_argument("--engine", choices=("openpyxl", "xlwings"), default="openpyxl",
                        help="底稿写入引擎，默认 openpyxl")
    parser.add_argument("--recalc", choices=("auto", "libreoffice", "xlwings"), default="auto")
    parser.add_argument("--timeout", type=positive_integer, default=120, help="每次 Excel 原生写入或重算的超时秒数")
    parser.add_argument("--out", help="确认单份底稿的标准文件名，例如 4220应收账款.xlsx")
    parser.add_argument("--local-amounts", action="store_true", help="仅供本地数据持有人输出真实输入的金额证据")
    parser.add_argument("--cas-routed", action="store_true", help="启用按科目路由的 CAS 筛查")
    parser.add_argument("--complete-vouchers", action="store_true", help="确认凭证已核对完整")
    parser.add_argument("--period-closed", action="store_true", help="确认相关损益结转已完成")
    parser.add_argument("--currency-closed", action="store_true",
                        help="确认外币折算及汇兑结转已完成，且 TB 已统一为记账本位币")
    parser.add_argument("--account-names", type=Path, metavar="FILE", help="已核实科目编码到名称的 JSON 映射")
    return parser.parse_args(argv)


def store(name):
    path = ROOT / "data" / name
    if path.resolve() != path:
        raise AuditError("出于数据安全，项目 data/ 下的数据目录不允许使用符号链接或重定向。")
    if not path.is_dir():
        raise AuditError("项目数据目录缺失。")
    return path


def load_adapter(name):
    if name != "demo_kingdee":
        raise AuditError("兼容入口只允许内置合成适配器。")
    from adapters.demo_kingdee import Adapter
    return Adapter()


def load_account_names(path):
    try:
        with path.open(encoding="utf-8-sig") as file:
            names = json.load(file)
    except (OSError, ValueError, RecursionError):
        raise AuditError("无法读取 CAS 科目名称映射。请检查文件是否为有效的 UTF-8 JSON。") from None
    if not isinstance(names, dict):
        raise AuditError("CAS 科目名称映射须为科目编码到已核实名称的 JSON 对象。")
    return confirmed_account_names(names)


def generate(args):
    tb, tb_kind = safe_path(args.tb)
    gl, gl_kind = safe_path(args.gl)
    if tb_kind != gl_kind or tb.parent != gl.parent or tb.samefile(gl):
        raise AuditError("TB 与 GL 须为同一数据目录中的两个独立文件。")
    prior = None
    if args.prior_tb is not None:
        prior, prior_kind = safe_path(args.prior_tb)
        if prior_kind != tb_kind or any(prior.samefile(path) for path in (tb, gl)):
            raise AuditError("上年审定数须为同类数据目录中的独立文件。")
    for path in (tb, gl, prior):
        if path is not None:
            require_audit_source(path)
    if tb_kind != "mock":
        raise AuditError("请通过隔离工作区运行。")
    account_names = None
    if args.account_names is not None:
        from core.v2.boundary import local
        try:
            folder = ROOT / "data" / "output"
            name = args.account_names.absolute().relative_to(folder).as_posix()
            path = local(folder, name)
            if path.suffix != ".json" or path.stat().st_size > 1000000:
                raise ValueError
        except (ValueError, OSError):
            raise AuditError("无法读取 CAS 科目名称映射。") from None
        account_names = load_account_names(path)
    with open(os.devnull, "w", encoding="utf-8") as quiet, redirect_stdout(quiet), redirect_stderr(quiet):
        adapter = load_adapter(args.adapter)
        source = source_totals(tb, adapter.tb_columns, adapter.tb_source, adapter.blank_tb_amounts_are_zero)
        gl_source = gl_source_totals(gl, adapter)
        data = adapter.transform(tb, gl)
        prior_rows = adapter.convert_prior_tb(prior) if prior is not None else None
        if prior is not None and not isinstance(prior_rows, tuple):
            raise AuditError("convert_prior_tb() 须返回 Standard_Prior_TB 记录元组。")
        data = replace(data, prior_tb=prior_rows)
    validate(data)
    try:
        ar_account = account_code(args.ar_account if args.ar_account is not None else adapter.ar_account)
    except ValueError:
        raise AuditError("应收一级科目编码无效。") from None
    if args.out and not re.fullmatch(r"[0-9]{4}[\u3400-\u9fff（）]{1,40}\.xlsx", args.out):
        raise AuditError("输出名称须由底稿编号和中文报表项目组成，例如 4220应收账款.xlsx。")
    if args.out and args.out.casefold() == MASTER_FILE.casefold():
        raise AuditError("输出名称与 Master TB 保留文件名冲突。")
    show_amounts = tb_kind == "mock" or args.local_amounts
    context = RunContext(args, Ledger(data), ar_account, account_names, adapter.cas_allowance_pairs,
                         store("output"), show_amounts)
    return run_generation(context, source, gl_source)


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    if argv and argv[0] in {"demo", "demo-suite", "workspace"}:
        from core.v2.cli import main as workflow
        return workflow(argv)
    if argv and argv[0] == "profile":
        return probe_main(argv[1:])
    args = parse_args(argv)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        try:
            return generate(args)
        except AuditError as exc:
            print(str(exc), file=sys.stderr)
        except Exception:
            print("运行异常。请在本地检查输入格式、适配器、模板和输出权限。", file=sys.stderr)
    print("FAILED")
    return 2


if __name__ == "__main__":
    raise SystemExit(main())

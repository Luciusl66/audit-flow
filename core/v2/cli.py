"""Interactive local operator workflow. Never accept an arbitrary workspace path."""
import argparse
import sys
from uuid import uuid4
import warnings

from adapters.declarative import NAMES, adapt, propose, check_profile, table_specs
from core.workbook_text import FIELD_LABELS
from core.schema import AuditError
from core.v2.boundary import ROOT, local, protected_root, read_json, require
from core.accounts import Ledger
from core.v2.demo import demo, demo_suite
from core.v2.catalog import ITEMS
from core.v2.suite import SuitePlan, propose_suite, validate_suite
from core.v2.workflow import import_pack, run, unpack
from core.v2.templates import LABELS
from core.v2.report_items import COMPONENTS, binding, identity


def ask(prompt):
    return input(prompt + " > ").strip()


def choose(prompt, choices):
    answer = ask(prompt + "（" + " / ".join(choices) + "）")
    require(answer in choices, "选项无效，本次未确认。")
    return choices[answer]


def yes(prompt):
    return choose(prompt, {"是": True, "否": False})


def safe_label(label):
    return "".join(c if c.isprintable() else "?" for c in str(label))[:160]


def confirm_plan(pos, name, plan):
    print(f"第 {pos} 本  {safe_label(name)}")
    for tab, spec in plan["sheets"].items():
        print(safe_label(tab), spec["class"], spec.get("reason", ""))
        if spec["class"] == "A":
            print("首行", spec["start"], "合计行", spec["total"], "写入列",
                  {LABELS[k][0]: v for k, v in spec["columns"].items()})
    if not yes("已核对空白写入区和公式，同意保留整本结构并仅填 A 类页"):
        return None
    index, item = identity(name)
    print("底稿索引（仅展示）", safe_label(index), "报表项目候选", safe_label(item))
    names = list(COMPONENTS.get(item, (item,))) if item else []
    if names:
        print("建议按名称归集", safe_label("、".join(names)))
    answer = ask("确认候选请填 YES，或填写 报表项目=一级科目名称,一级科目名称。全账通用表填 ALL")
    if answer == "ALL":
        return "ALL"
    if answer == "YES":
        return binding(item, names)
    require("=" in answer, "请按名称确认科目范围，不能使用底稿索引。")
    item, text = answer.split("=", 1)
    return binding(item, text.replace("，", ",").split(","))


def propose_v2(root, path, kind, layout):
    encoding = None
    if path.suffix.lower() == ".csv":
        encoding = choose("CSV 编码", {"UTF-8": "utf-8-sig", "GBK": "gb18030", "GB18030": "gb18030"})
    rules = ask("该表清洗规则 JSON 的相对路径，无规则或尝试公开预设请留空")
    clean = read_json(local(root, rules)) if rules else None
    return propose(path, kind, layout, ask, clean=clean, encoding=encoding, presets=True)


def preview(paths, cfg, *, sample=None):
    if sample is None:
        sample = adapt(paths, cfg)
    for source, rows in sample.source_rows.items():
        count, totals = sample.controls[source]
        print(source, "有效行", count, "排除行", len(sample.excluded[source]))
        for line, row in zip(sample.lines[source][:3], rows[:3], strict=True):
            print("原行", line, "非空字段", "、".join(FIELD_LABELS.get(k, k) for k, v in vars(row).items()
                                                   if v is not None and v != "" and k != "is_profit_close"))
        print("独立控制数（元）", "，".join(f"{FIELD_LABELS[k]} {v:.2f}" for k, v in totals.items()))
    return sample.digests


def confirm_suite(root, sample, cfg):
    ledger = Ledger(sample.data)

    def select(line, options):
        print("标准余额表行", line, "可选项目", "、".join(options or ITEMS))
        return ask("核对原表后输入唯一报表项目全名，无法整体归属时取消")

    saved = ask("通用映射 JSON 相对路径，首次使用请留空")
    mapping = read_json(local(root, saved)) if saved else propose_suite(ledger, select)
    validate_suite(ledger, mapping)
    for code in ledger.current.roots:
        line = ledger.by_code[code][0][0]
        print("余额表原行", sample.lines["tb"][line-2], "归入", mapping["roots"][code][1])
    if any(ITEMS[item].profit for _, item in mapping["roots"].values()):
        marked = "is_profit_close" in cfg["tables"]["gl"]["columns"]
        question = "已核实每张凭证的损益结转标记" if marked else "序时账未标记，确认不含损益结转凭证"
        require(yes(question), "请在序时账增加损益结转标记列，整张凭证一致填是或否。")
    require(yes("确认全部一级科目归属、借正贷负及损益方向，生成六册未审底稿"), "未确认六册映射。")
    return SuitePlan(mapping)


def wizard(root):
    print("仅使用专用工作区内的相对路径。首次使用请先用合成账表验收模板。")
    paths = {"tb": local(root, ask("科目余额表")), "gl": local(root, ask("序时账"))}
    prior = ask("上年审定数文件，未取得请留空")
    if prior:
        paths["prior"] = local(root, prior)
    saved = ask("已有输入配置路径，普通新建请留空，高级新建填 V2")
    advanced = saved == "V2"
    if advanced:
        saved = ""
    cfg = read_json(local(root, saved)) if saved else None
    if advanced or (saved and cfg.get("version") == 2 and "aux_tb" in cfg.get("tables", {})):
        aux = ask("独立辅助余额表，按配置顺序用 | 分隔，没有请留空")
        if aux:
            paths["aux_tb"] = [local(root, name) for name in aux.split("|")]
    if saved:
        check_profile(cfg, paths)
        cfg["year"] = int(ask("本期年度（复用时重新确认）"))
        cfg["complete"] = yes("本次已取得完整账套和完整凭证")
    else:
        layout = choose("余额格式", {"借贷分列": "split", "借正贷负": "signed", "方向加余额": "directed"})
        cfg = dict(version=2 if advanced else 1, year=int(ask("本期年度")), currency="CNY", layout=layout,
                   unit=choose("金额单位", {k: k for k in ("元", "千元", "万元")}),
                   date=choose("日期格式", {k: k for k in ("YYYY-MM-DD", "YYYY/MM/DD", "YYYYMMDD")}),
                   blank_zero=yes("确认空白金额均代表零"),
                   subtotals="exclude" if yes("排除科目编码或名称为合计、总计、小计的汇总行") else "reject",
                   complete=yes("已取得完整账套和完整凭证"), confirmed=True,
                   tables={})
        for k, p in paths.items():
            if k == "aux_tb":
                cfg["tables"][k] = [propose_v2(root, file, k, layout) for file in p]
            elif advanced:
                cfg["tables"][k] = propose_v2(root, p, k, layout)
            else:
                cfg["tables"][k] = propose(p, k, layout, ask)
    check_profile(cfg, paths)
    print("年度", cfg["year"], "币种 CNY，单位", cfg["unit"], "格式", cfg["layout"], cfg["date"],
          "空白视为零", cfg["blank_zero"], "汇总行", cfg["subtotals"], "全账", cfg["complete"])
    for kind, _, spec in table_specs(cfg["tables"]):
        print(kind, "工作表序号", spec["sheet"]+1, "数据首行", spec["start"])
        if "clean" in spec:
            print("清洗规则（列从 0 起）", spec["clean"])
        for k, i in spec["columns"].items():
            print(f"  {NAMES.get(k, k)} ← 第 {i+1} 列  {safe_label(spec['headers'][i])}")
    sample = adapt(paths, cfg)
    digests = preview(paths, cfg, sample=sample)
    require(yes("已对照原表合计核对控制数、排除行、映射、期间、单位、科目层级、方向及辅助口径"), "未确认输入。")
    pack_name = ask("内置六册填 通用，已有模板包填路径，新建外部模板包请留空")
    if pack_name == "通用":
        payload = confirm_suite(root, sample, cfg)
    elif pack_name:
        path = local(root, pack_name)
        require(path.stat().st_size <= 110_000_000)
        payload = path.read_bytes()
        books, _ = unpack(payload)
        for item, _ in books:
            print(safe_label(item["filename"]), safe_label(item["subjects"]), item["plan"]["sha256"])
            for name, spec in item["plan"]["sheets"].items():
                print(safe_label(name), safe_label(spec))
        require(yes("已核对可信模板包版本、授权与科目范围，保留原结构并复用映射"), "未确认模板。")
    else:
        names = ask("空白模板、目录或 ZIP，可用 | 分隔").split("|")
        payload = import_pack(root, names, confirm_plan)
    return run(root, paths, cfg, payload, confirmed_digests=digests)


def main(argv):
    parser = argparse.ArgumentParser(description="demo-suite 演示通用六册，demo 演示外部模板，workspace 仅供专用隔离环境。")
    parser.add_argument("mode", choices=("demo", "demo-suite", "workspace"))
    if len(argv) != 1 and "--help" not in argv and "-h" not in argv:
        print("参数无效。请用 --help。", file=sys.stderr)
        return 2
    args = parser.parse_args(argv)
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("error", UserWarning)
            if args.mode in ("demo", "demo-suite"):
                output = local(ROOT, "data/output")
                folder = output / ("演示_" + uuid4().hex[:10])
                folder.mkdir()
                generate = demo_suite if args.mode == "demo-suite" else demo
                destination, passed = generate(folder)
                print("合成演示", destination.relative_to(ROOT))
            else:
                destination, passed = wizard(protected_root())
                print(destination.name)
            print("勾稽通过，请检查待复核事项。" if passed else "勾稽未通过，禁止作为已复核底稿使用。")
            return 0 if passed else 1
    except AuditError as exc:
        print(str(exc), file=sys.stderr)
    except (KeyboardInterrupt, EOFError):
        print("已取消。", file=sys.stderr)
    except Exception:
        print("未发布。请在本地检查文件格式、配置、授权和存储空间。", file=sys.stderr)
    return 2

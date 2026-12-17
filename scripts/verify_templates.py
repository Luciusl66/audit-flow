"""Synthetic-only batch trial. Local reports contain sensitive mappings; never publish them."""
import argparse
from collections import Counter
import json
from pathlib import Path
import sys

from core.schema import AuditError
from core.v2.boundary import ROOT, digest, local, require
from core.v2.native_trial import excel_session, exercise
from core.v2.report_items import is_reference
from core.v2.trial_scan import inventory, metrics
from core.v2.workflow import encode


def trial(root, output, groups, scenario, pack=None, expand=False):
    require(not output.is_relative_to(ROOT) and not output.is_relative_to(root), "结果必须存放在独立目录")
    output.mkdir(exist_ok=False)
    items = inventory(root, groups)
    current = encode(dict(version=1, groups=groups, files=items))
    if pack:
        saved = json.loads(pack.read_bytes())
        # Earlier manifests also contained reference examples. Never relax the
        # file hash or structural check for any retained workbook.
        saved["files"] = [f for f in saved["files"] if not is_reference(f["file"])]
        require(encode(saved) == current, "源文件或结构已更改，须重新适配。")
        items = saved["files"]
    (output / "trial.local.json").write_bytes(current)
    print(metrics(items), flush=True)
    candidates = [(n, item) for n, item in enumerate(items, 1) if not item["risks"]
                  and any("inputs" in s for s in item["sheets"])]
    if expand:
        candidates = [(n, item) for n, item in candidates if any(
            s["role"] == "detail" and set(s.get("inputs", [])) == {"opening", "debit", "credit"}
            and "closing" in s["columns"] for s in item["sheets"])]
    results = []
    with (output / "result.local.jsonl").open("x", encoding="utf-8") as journal:
        with excel_session() as app:
            for n, item in candidates:
                source = local(root, item["file"])
                dest = output / f"合成_{n:03d}{item['format']}"
                try:
                    result = exercise(app, source, item, dest, scenario, expand=expand)
                except AuditError as ex:
                    result = {"problem": str(ex)}
                except Exception as ex:
                    result = {"problem": "原生处理异常 " + type(ex).__name__}
                journal.write(json.dumps(dict(n=n, **result), ensure_ascii=False)+"\n")
                journal.flush()
                results.append(result)
                if len(results) % 5 == 0:
                    print("completed", len(results), flush=True)
    require(all(digest(local(root, f["file"]).read_bytes()) == f["sha256"] for f in items if "sha256" in f))
    print(Counter(r.get("problem", "回读完成") for r in results))
    print("controls", Counter((r["checks"], bool(r["cross"]), r["errors"]) for r in results if "checks" in r))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="仅使用合成账套，验证已获授权的本地空白模板")
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--groups", type=int, nargs="+", required=True)
    parser.add_argument("--reuse", type=Path)
    parser.add_argument("--expand", action="store_true", help="仅在副本上压测明细插行")
    parser.add_argument("--trusted-blank-templates", action="store_true", required=True)
    args = parser.parse_args()
    try:
        trial(args.source.resolve(), args.output.resolve(), args.groups, int(bool(args.reuse)), args.reuse, args.expand)
    except Exception as exc:
        print("未完成", str(exc) if isinstance(exc, AuditError) else type(exc).__name__, file=sys.stderr)
        raise SystemExit(2)

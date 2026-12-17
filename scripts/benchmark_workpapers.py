"""Measure local XLSX staging with synthetic GL rows, without running Office."""

import argparse
from dataclasses import replace
import hashlib
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from time import perf_counter
import tracemalloc

from adapters.demo_kingdee import Adapter
from core.accounts import Ledger
from core.blueprint import load_blueprints
from core.excel_writer import ExcelWriter
from core.fillers import make_filler
from core.pipeline.subjects import DATA_ONLY_WRITERS
from core.schema import ZERO
from run import ROOT, select_subjects


def benchmark(rows, subjects):
    mock = ROOT / "data" / "mock"
    data = Adapter().transform(mock / "mock_tb.xlsx", mock / "mock_gl.csv")
    if rows < len(data.gl):
        raise ValueError(f"Use at least {len(data.gl)} GL rows.")
    # Zero-turnover lines preserve TB controls while scaling the raw sheet.
    sample = replace(data.gl[0], debit=ZERO, credit=ZERO, is_profit_close=False)
    data = replace(data, gl=data.gl + tuple(replace(sample, voucher_no=f"SYN-{i}")
                                           for i in range(rows - len(data.gl))))
    digest = hashlib.sha256()
    size = 0
    with TemporaryDirectory(dir=ROOT / "data" / "output") as directory:
        tracemalloc.start()
        start = perf_counter()
        try:
            ledger = Ledger(data)
            selected, _, _ = select_subjects(subjects, load_blueprints(), ledger)
            native_only = [code for code, (blueprint, _) in selected.items() if blueprint.archetype in DATA_ONLY_WRITERS]
            selected = {code: spec for code, spec in selected.items() if code not in native_only}
            if not selected:
                raise ValueError("The staging benchmark excludes templates that require native Excel.")
            for index, (blueprint, accounts) in enumerate(selected.values()):
                scratch = Path(directory) / str(index)
                scratch.mkdir()
                with ExcelWriter("openpyxl", blueprint, scratch, 120) as writer:
                    layout = make_filler(writer, ledger, accounts).populate()
                    if layout.issues:
                        raise ValueError("Synthetic fixture failed a schedule control.")
                    actual = writer.apply()
                    digest.update(repr((sorted(actual.items()), layout.checks)).encode())
                    size += writer.stage.stat().st_size
            elapsed = perf_counter() - start
            _, peak = tracemalloc.get_traced_memory()
        finally:
            tracemalloc.stop()
    return {"gl_rows": rows, "subjects": list(selected), "native_only_skipped": native_only, "seconds": round(elapsed, 3),
            "peak_python_mib": round(peak / 2**20, 2), "xlsx_bytes": size,
            "formula_control_sha256": digest.hexdigest()}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--rows", type=int, default=10_000)
    parser.add_argument("--subjects", default="1122,6001")
    options = parser.parse_args()
    print(json.dumps(benchmark(options.rows, options.subjects)))

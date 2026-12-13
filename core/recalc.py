"""Local Office recalculation, formula scanning, and cache preservation."""

from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from importlib.util import find_spec
import os
from pathlib import Path
from posixpath import join, normpath
import re
from shutil import which
import subprocess
import sys
from xml.etree.ElementTree import SubElement, register_namespace, tostring
from zipfile import BadZipFile, ZipFile
from zlib import error as CompressionError

from defusedxml.ElementTree import DefusedXMLParser, fromstring, parse
from openpyxl.formula.tokenizer import Tokenizer, TokenizerError
from openpyxl.formula.translate import Translator, TranslatorError
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
ERRORS = frozenset(("#REF!", "#VALUE!", "#N/A", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!",
                    "#SPILL!", "#CALC!", "#GETTING_DATA", "#BLOCKED!", "#CONNECT!", "#FIELD!"))
register_namespace("", MAIN)


def tag(name):
    return f"{{{MAIN}}}{name}"


@dataclass(frozen=True)
class Cache:
    kind: str
    value: str

    def number(self):
        if self.kind != "n":
            return None
        try:
            number = Decimal(self.value)
        except InvalidOperation:
            return None
        return number if number.is_finite() else None


@dataclass(frozen=True)
class Calculation:
    backend: str
    caches: dict[tuple[str, str], Cache]
    issues: tuple[tuple[str, str], ...]
    note: str = ""


class BackendUnavailable(Exception):
    """An engine discovery failure with a fixed diagnostic safe for the report."""


class FormulaMismatch(Exception):
    """The recalculated formula could not be matched to the original formula."""


class _NoFormulas:
    """XML parser target for raw sheets. Avoid constructing a tree for the full ledger."""

    formula_tag = tag("f")

    def start(self, name, attributes):
        if name == self.formula_tag:
            raise FormulaMismatch


def sheet_parts(archive):
    workbook = fromstring(archive.read("xl/workbook.xml"))
    links = fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    targets = {link.attrib["Id"]: link.attrib["Target"] for link in links}
    sheets = workbook.find(tag("sheets"))
    if sheets is None:
        raise ValueError("Workbook has no sheet list.")
    paths = {}
    for sheet in sheets:
        target = targets[sheet.attrib[f"{{{REL}}}id"]]
        paths[sheet.attrib["name"]] = target.lstrip("/") if target.startswith("/") else normpath(join("xl", target))
    return paths


def formulas(book):
    return {
        (sheet.title, cell.coordinate): cell.value
        for sheet in book.worksheets
        for row in sheet.iter_rows()
        for cell in row
        if cell.data_type == "f"
    }


def formula_tokens(expression):
    for token in Tokenizer(expression).items:
        value = token.value
        if token.subtype == "RANGE":
            # Excel can omit quotes around simple sheet names when it resaves a file.
            value = re.sub(r"^'([\w.]+)'(?=!)", r"\1", value)
        elif token.type == "FUNC" and token.subtype == "OPEN":
            value = value.upper()
        yield token.type, token.subtype, value


def equivalent_formula(expected, actual):
    """Allow Office's sheet quoting and function casing without changing literals or references."""
    if not isinstance(expected, str) or not isinstance(actual, str):
        return False
    try:
        return expected == actual or tuple(formula_tokens(expected)) == tuple(formula_tokens(actual))
    except (ValueError, TokenizerError):
        return False


def same_formula(expected, saved, address, shared):
    kind = saved.get("t", "normal")
    if isinstance(expected, DataTableFormula):
        if kind != "dataTable":
            return False
        original = dict(expected)
        return all(saved.get(key) == original.get(key)
                   for key in ("ref", "dt2D", "dtr", "r1", "r2", "del1", "del2"))
    if isinstance(expected, ArrayFormula):
        if kind != "array" or expected.ref != saved.get("ref"):
            return False
        expected = expected.text
    elif kind not in ("normal", "shared"):
        return False
    if not isinstance(expected, str):
        return False
    try:
        if kind == "shared":
            origin, bounds, expression = shared[saved.get("si")]
            if address not in bounds:
                return False
            actual = expression if address == origin else Translator(expression, origin=origin).translate_formula(address)
        elif saved.text:
            actual = f"={saved.text}"
        else:
            return False
        return equivalent_formula(expected, actual)
    except (KeyError, ValueError, TokenizerError, TranslatorError):
        return False


def read_caches(path, expected, *, require_exact=False):
    """Read matching caches. A finished workbook must also retain the entire formula set."""
    caches = {}
    observed = set()
    with ZipFile(path) as archive:
        parts = sheet_parts(archive)
        expected_sheets = {key[0] for key in expected}
        for name, part in parts.items():
            if name not in expected_sheets:
                if require_exact:
                    with archive.open(part) as stream:
                        parse(stream, parser=DefusedXMLParser(target=_NoFormulas()))
                continue
            root = fromstring(archive.read(part))
            shared = {}
            for cell in root.iter(tag("c")):
                formula = cell.find(tag("f"))
                if formula is None or formula.get("t") != "shared" or not formula.text:
                    continue
                group = formula.get("si")
                if group is None or group in shared or not formula.get("ref") or not cell.get("r"):
                    raise FormulaMismatch
                shared[group] = cell.get("r"), CellRange(formula.get("ref")), f"={formula.text}"
            for cell in root.iter(tag("c")):
                key = (name, cell.get("r"))
                formula = cell.find(tag("f"))
                if formula is None:
                    continue
                if require_exact:
                    if key not in expected or key in observed:
                        raise FormulaMismatch
                    observed.add(key)
                if key not in expected:
                    continue
                if not same_formula(expected[key], formula, key[1], shared):
                    raise FormulaMismatch
                kind = cell.get("t", "n")
                value = cell.find(tag("v"))
                if value is not None and kind in {"n", "str", "b", "e"}:
                    if value.text is not None or kind == "str":
                        caches[key] = Cache(kind, value.text or "")
    if require_exact and observed != expected.keys():
        raise FormulaMismatch
    return caches


def scan(expected, caches):
    issues = []
    for (sheet, coordinate), formula in expected.items():
        key = (sheet, coordinate)
        position = f"{sheet}!{coordinate}"
        cache = caches.get(key)
        if isinstance(formula, str) and "#REF!" in formula.upper():
            issues.append((position, "公式包含 #REF!"))
        if cache is None:
            issues.append((position, "缺少公式结果缓存或公式已丢失"))
        elif cache.kind == "e":
            issues.append((position, cache.value if cache.value in ERRORS else "Excel 公式错误"))
        elif cache.kind == "n" and cache.number() is None:
            issues.append((position, "数值缓存无效"))
    return tuple(issues)


def write_caches(source, target, caches):
    """Copy result caches into the original package without adopting Office rewrites."""
    with ZipFile(source) as original, ZipFile(target, "w") as result:
        by_name = sheet_parts(original)
        names = {by_name[sheet]: sheet for sheet, _ in caches}
        for entry in original.infolist():
            payload = original.read(entry.filename)
            if entry.filename in names:
                sheet = names[entry.filename]
                root = fromstring(payload)
                for cell in root.iter(tag("c")):
                    cache = caches.get((sheet, cell.get("r")))
                    if cache is None or cell.find(tag("f")) is None:
                        continue
                    cell.set("t", cache.kind)
                    value = cell.find(tag("v"))
                    if value is None:
                        value = SubElement(cell, tag("v"))
                    value.text = cache.value
                payload = tostring(root, encoding="utf-8")
            result.writestr(entry, payload)


def excel_worker(source, target):
    import xlwings as xw

    with xw.App(visible=False, add_book=False) as app:
        app.display_alerts = False
        app.enable_events = False
        app.api.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        book = app.books.open(str(source), update_links=False, read_only=True)
        try:
            app.api.CalculateFullRebuild()
            book.save(str(target))
        finally:
            book.close()


def soffice_path():
    binary = which("soffice") or which("libreoffice")
    if binary or os.name != "nt":
        return binary
    for variable in ("ProgramFiles", "ProgramFiles(x86)"):
        base = os.environ.get(variable)
        if base:
            candidate = Path(base) / "LibreOffice" / "program" / "soffice.com"
            if candidate.is_file():
                return str(candidate)
    return None


def engine_command(backend, source, folder):
    if backend == "xlwings":
        if find_spec("xlwings") is None:
            raise BackendUnavailable("未安装 xlwings")
        return [sys.executable, str(Path(__file__).resolve()), "--excel-worker", str(source), str(folder / source.name)]
    binary = soffice_path()
    if binary is None:
        raise BackendUnavailable("未找到 soffice")
    return [
        binary, f"-env:UserInstallation={(folder / 'profile').as_uri()}", "--headless",
        "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(folder), str(source),
    ]


def recalculate(source, expected, backend, timeout):
    order = ("xlwings", "libreoffice") if os.name == "nt" else ("libreoffice",)
    candidates = order if backend == "auto" else (backend,)
    if backend == "none":
        return Calculation("none", {}, scan(expected, {}), "本次执行跳过了公式重算。")
    failures = []
    for name in candidates:
        folder = source.parent / name
        try:
            command = engine_command(name, source, folder)
            folder.mkdir()
            env = {**os.environ, "TMP": str(folder), "TEMP": str(folder), "TMPDIR": str(folder)}
            subprocess.run(command, cwd=folder, env=env,
                           stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                           check=True, timeout=timeout)
        except BackendUnavailable as error:
            reason = str(error)
        except subprocess.TimeoutExpired:
            reason = "引擎运行超时"
        except subprocess.SubprocessError:
            reason = "引擎执行失败"
        except OSError:
            reason = "引擎启动或暂存目录创建失败"
        else:
            try:
                caches = read_caches(folder / source.name, expected)
            except FormulaMismatch:
                reason = "重算文件中的公式与待重算公式不一致"
            except FileNotFoundError:
                reason = "未生成重算工作簿"
            except OSError:
                reason = "无法读取重算工作簿"
            except (BadZipFile, CompressionError, KeyError, RuntimeError, SyntaxError, ValueError):
                reason = "重算工作簿损坏或格式无效"
            else:
                return Calculation(name, caches, scan(expected, caches), "；".join(failures))
        # Child process output and OS/parser exceptions can contain local data or paths.
        failures.append(f"{name}: {reason}")
    return Calculation("unavailable", {}, scan(expected, {}), "；".join(failures))


if __name__ == "__main__" and len(sys.argv) == 4 and sys.argv[1] == "--excel-worker":
    excel_worker(Path(sys.argv[2]), Path(sys.argv[3]))

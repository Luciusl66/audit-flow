"""Choose a calculation backend and verify the native writer's final save."""

from core.recalc import Calculation, FormulaMismatch, read_caches, recalculate, scan
from core.schema import AuditError


def native_calculation(path, actual):
    try:
        caches = read_caches(path, actual)
    except FormulaMismatch:
        raise AuditError("Excel 缓存对应公式与预期公式不一致。") from None
    return Calculation("xlwings", caches, scan(actual, caches))


def calculation_for(args, stage, actual, *, native_writer=False):
    if native_writer and args.recalc in ("auto", "xlwings"):
        return native_calculation(stage, actual)
    return recalculate(stage, actual, args.recalc, args.timeout)


def verify_native_save(final, actual, calculation, evaluate, original):
    # A failed external recalc must remain a review file. Native caches cannot
    # stand in for the missing backend the caller explicitly requested.
    if calculation.backend in {"none", "unavailable"} or (
        calculation.backend == "libreoffice" and calculation.issues
    ):
        return
    saved = native_calculation(final, actual)
    if evaluate(saved) != original or (
        calculation.backend == "xlwings" and saved.caches != calculation.caches
    ):
        raise AuditError("最终 Excel 工作簿的公式缓存与勾稽报告不一致。")
